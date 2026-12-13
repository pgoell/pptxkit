import { createHash } from 'node:crypto';
import { stat } from 'node:fs/promises';
import { join } from 'node:path';
import { apply, history, parseDeck, replay, rewind } from '../deck/index.js';
import { appendLine, readLines, readText, writeText } from './files.js';

/**
 * @typedef {import('../deck/index.js').Deck} Deck
 * @typedef {import('../deck/index.js').Entry} Entry
 * @typedef {import('../deck/index.js').Tx} Tx
 * @typedef {import('../deck/index.js').Refusal} Refusal
 */

const SNAPSHOT_EVERY = 100;

/** @param {unknown} value */
const markOf = (value) =>
  createHash('sha256').update(JSON.stringify(value)).digest('hex').slice(0, 8);

/** @param {string} dir */
export const pathsOf = (dir) => ({
  draft: join(dir, '.deck/draft'),
  lock: join(dir, '.deck/lock'),
  log: join(dir, '.deck/log.jsonl'),
  refused: join(dir, '.deck/refused.jsonl'),
  snapshot: join(dir, '.deck/snapshot.json'),
});

/**
 * The truth about a deck folder, in `.deck/`: a snapshot of the deck and a log
 * of what landed. A change is in the log, on the disk, before any other file
 * shows it. Use it only while holding the lock.
 */
export class Store {
  /** @type {Entry[]} */
  log = [];
  #snapshot = 0;
  /** The mark of the version that the log starts from. */
  #start = '';
  /** Tells whether somebody else has written to `.deck/`. */
  #seen = '';
  /** @type {Map<string, number>} the version that last changed a slide, or '' for the rest of the deck */
  #changed = new Map();
  #paths;

  /** @param {string} dir */
  constructor(dir) {
    this.#paths = pathsOf(dir);
    /** @type {Deck} */
    this.deck = /** @type {any} */ (undefined);
  }

  exists = async () => (await readText(this.#paths.snapshot)) !== undefined;

  /**
   * Starts a log, in memory until `save`. Its first version is marked by what the
   * deck holds, so two copies of one folder agree on it.
   *
   * @param {Deck} deck
   */
  begin({ version, ...deck }) {
    this.deck = /** @type {Deck} */ ({ version, ...deck });
    this.#start = markOf(deck);
    this.#snapshot = version;
  }

  save = () =>
    writeText(
      this.#paths.snapshot,
      JSON.stringify({ start: this.#start, deck: this.deck }),
      this.#paths.draft,
    );

  async #look() {
    const files = [this.#paths.log, this.#paths.snapshot].map((path) =>
      stat(path).catch(() => undefined),
    );
    return (await Promise.all(files))
      .map((file) => `${file?.ino} ${file?.size} ${file?.mtimeMs}`)
      .join();
  }

  /** Reads `.deck/`, unless nobody has written to it since the last time. */
  async load() {
    const now = await this.#look();
    if (now === this.#seen) return;
    const saved = JSON.parse((await readText(this.#paths.snapshot)) ?? '{}');
    const snapshot = parseDeck(saved.deck);
    this.#start = saved.start;
    this.log = await readLines(this.#paths.log);
    this.deck = replay(snapshot, this.log);
    this.#snapshot = snapshot.version;
    this.#changed.clear();
    let after = this.deck;
    for (const before of history(
      this.deck,
      this.log,
      (this.log[0]?.version ?? after.version + 1) - 1,
    )) {
      this.#note(before, after);
      after = before;
    }
    this.#seen = now;
  }

  /**
   * @param {Deck} before
   * @param {Deck} after
   */
  #note(before, after) {
    const ids = Object.keys({ ...before.slides, ...after.slides });
    const touched = ids.filter((id) => before.slides[id] !== after.slides[id]);
    const { slides: _a, version: _b, ...rest } = before;
    if (
      Object.entries(rest).some(([key, value]) => after[key] !== value) ||
      Object.keys(before).length !== Object.keys(after).length
    ) {
      touched.push('');
    }
    for (const id of touched)
      this.#changed.set(id, Math.max(after.version, this.#changed.get(id) ?? 0));
  }

  /**
   * Whether a slide, or the rest of the deck for '', is still as it was at a version.
   *
   * @param {string} id
   * @param {number} version
   */
  isCurrent = (id, version) => (this.#changed.get(id) ?? 0) <= version;

  /**
   * A version as the files write it: its number, and a mark that no other
   * history of this deck has. So a number that somebody counted up, or that
   * comes from another copy of the folder, is not taken for one of ours.
   *
   * @param {number} version
   */
  label(version) {
    const entry = this.log.find((each) => each.version === version);
    return `${version}-${entry ? markOf(entry.tx.id) : this.#start}`;
  }

  /**
   * @param {unknown} label
   * @returns {number | undefined} undefined if this deck never had that version
   */
  versionOf(label) {
    const version = Number.parseInt(String(label), 10);
    const first = (this.log[0]?.version ?? this.deck.version + 1) - 1;
    const isOurs =
      version >= first && version <= this.deck.version && this.label(version) === label;
    return isOurs ? version : undefined;
  }

  /** @param {number} version */
  at = (version) => rewind(this.deck, this.log, version);

  /** @param {Tx} tx */
  async commit(tx) {
    const { deck, entry, refused } = apply(this.deck, tx, this.log);
    if (entry) {
      this.#seen = '';
      await appendLine(this.#paths.log, entry);
      this.log.push(entry);
      this.#note(this.deck, deck);
      this.deck = deck;
      if (deck.version - this.#snapshot >= SNAPSHOT_EVERY) {
        await this.save();
        this.#snapshot = deck.version;
      }
      this.#seen = await this.#look();
    }
    return { refused };
  }

  /** @param {Refusal[]} refused */
  noteRefused = (refused) =>
    appendLine(this.#paths.refused, { version: this.deck.version, refused });
}
