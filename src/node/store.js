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
  #size = -1;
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

  /** @param {Deck} deck */
  create = (deck) => writeText(this.#paths.snapshot, JSON.stringify(deck), this.#paths.draft);

  #logSize = async () => (await stat(this.#paths.log).catch(() => undefined))?.size ?? 0;

  /** Reads `.deck/`, unless nobody has written to it since the last time. */
  async load() {
    const size = await this.#logSize();
    if (size === this.#size) return;
    const snapshot = parseDeck(JSON.parse((await readText(this.#paths.snapshot)) ?? 'null'));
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
    this.#size = size;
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

  /** @param {number} version */
  at = (version) => rewind(this.deck, this.log, version);

  /** @param {Tx} tx */
  async commit(tx) {
    const { deck, entry, refused } = apply(this.deck, tx, this.log);
    if (entry) {
      this.#size = -1;
      await appendLine(this.#paths.log, entry);
      this.log.push(entry);
      this.#note(this.deck, deck);
      this.deck = deck;
      if (deck.version - this.#snapshot >= SNAPSHOT_EVERY) {
        await this.create(deck);
        this.#snapshot = deck.version;
      }
      this.#size = await this.#logSize();
    }
    return { refused };
  }

  /** @param {Refusal[]} refused */
  noteRefused = (refused) =>
    appendLine(this.#paths.refused, { version: this.deck.version, refused });
}
