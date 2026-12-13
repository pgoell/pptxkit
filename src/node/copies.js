import { existsSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { diff, NewerFormat, parseDeck, same } from '../deck/index.js';
import { namesIn, readText, removeFile, writeText } from './files.js';
import { pathsOf } from './store.js';

/**
 * @typedef {import('../deck/index.js').Deck} Deck
 * @typedef {import('../deck/index.js').Op} Op
 * @typedef {import('./store.js').Store} Store
 *
 * @typedef {{ file: string, message: string }} Problem
 * @typedef {{ file: string, say: () => string }} Fault a problem whose message can name the deck's version, which a change in the same call still raises
 * @typedef {{ label: unknown, version: number, value: any, unlock: string[] }} Copy what a file says, and the version it was written from; -1 if there is no log that knows
 */

const MAIN = 'deck.json';

/** For so many milliseconds a file may be gone because an editor is saving it. */
const SAVING = 100;

/** @param {string} dir */
export const hasMain = (dir) => existsSync(join(dir, MAIN));

/** @param {string} id */
export const slideFile = (id) => `slides/${id}.json`;

/** @param {Deck} deck */
function mainOf({ slides: _slides, version: _version, ...main }) {
  return main;
}

/** The files that people and agents edit: `deck.json` and one file per slide. */
export class Copies {
  /** @type {Copy | undefined} */
  main;
  /** @type {Map<string, Copy>} */
  slides = new Map();
  /** @type {Fault[]} */
  #faults = [];
  /** @type {Map<string, string | undefined>} what each file held; undefined if it could not be read */
  texts = new Map();

  /** @param {string} file */
  isBroken = (file) => this.#faults.some((fault) => fault.file === file);

  /**
   * @param {string} file
   * @param {string | (() => string)} message
   */
  report = (file, message) =>
    this.#faults.push({ file, say: typeof message === 'string' ? () => message : message });

  /** @returns {Problem[]} */
  get problems() {
    return this.#faults.map(({ file, say }) => ({ file, message: say() }));
  }

  /**
   * What was edited in the files, as one transaction, so that a block can move
   * from one file to another. Each operation says what its file was written from.
   *
   * @param {Store} store
   */
  edits(store) {
    const { deck } = store;
    /** @type {Op[]} */
    const ops = [];

    /**
     * @param {string} id
     * @param {number} version
     * @param {(past: Deck) => Deck} change
     */
    const edit = (id, version, change) => {
      const base = store.isCurrent(id, version) ? deck.version : version;
      const past = store.at(base);
      for (const op of diff(past, change(past))) ops.push({ ...op, base });
    };

    const { main } = this;
    if (main && !same(main.value, mainOf(deck))) {
      edit('', main.version, ({ slides, version }) => ({ ...main.value, slides, version }));
    }
    for (const [id, { version, value }] of this.slides) {
      if (same(value, deck.slides[id])) continue;
      edit(id, version, (past) => ({ ...past, slides: { ...past.slides, [id]: value } }));
    }
    for (const id of main ? Object.keys(deck.slides) : []) {
      if (this.texts.has(slideFile(id))) continue;
      edit(id, main?.version ?? 0, ({ slides: { [id]: _gone, ...slides }, ...past }) => ({
        ...past,
        slides,
      }));
    }
    return {
      base: Math.min(deck.version, ...ops.map((op) => op.base ?? 0)),
      ops: [...ops.filter(({ t }) => t === 'del'), ...ops.filter(({ t }) => t !== 'del')],
      unlock: [main, ...this.slides.values()].flatMap((copy) => copy?.unlock ?? []),
    };
  }
}

class WrongVersion extends Error {
  /** @param {() => string} say */
  constructor(say) {
    super(say());
    this.say = say;
  }
}

/**
 * @param {string} dir
 * @param {Store} [store] left out for a folder that has no log yet
 */
export async function readCopies(dir, store) {
  const copies = new Copies();

  /**
   * @param {string} file
   * @param {boolean} isNew
   * @param {unknown} label
   */
  function versionOf(file, isNew, label) {
    if (!store) return -1;
    const version = store.versionOf(label) ?? (isNew ? store.deck.version : undefined);
    if (version !== undefined) return version;
    throw new WrongVersion(
      () =>
        `${label === undefined ? 'It has no version' : `This deck never had version ${JSON.stringify(label)}`}. Put back the version that ${file} had when you read it. To take your edit as it is, over all later ones, use ${JSON.stringify(store.label(store.deck.version))}.`,
    );
  }

  /**
   * @param {string} file
   * @param {boolean} isNew whether the deck does not have it yet
   * @param {(value: any) => unknown} check throws if the value cannot be part of the deck
   * @returns {Promise<Copy | undefined>}
   */
  async function read(file, isNew, check) {
    try {
      const text = await readText(join(dir, file));
      if (text === undefined) return undefined;
      copies.texts.set(file, text);
      const { version: label, unlock = [], ...value } = JSON.parse(text);
      check(value);
      if (!Array.isArray(unlock)) throw new Error('unlock is not a list of ids');
      return { label, version: versionOf(file, isNew, label), value, unlock };
    } catch (error) {
      if (error instanceof NewerFormat) throw error;
      if (!copies.texts.has(file)) copies.texts.set(file, undefined);
      copies.report(
        file,
        error instanceof WrongVersion ? error.say : /** @type {Error} */ (error).message,
      );
      return undefined;
    }
  }

  const main = await read(MAIN, false, (value) => {
    parseDeck({ ...value, version: 0, slides: {} });
    if (store && value.id !== store.deck.id) throw new Error('It belongs to another deck');
  });
  if (main) copies.main = main;
  const around = store?.deck ?? (main && { ...main.value, version: 0 });

  /** @param {string[]} ids */
  async function readSlides(ids) {
    for (const id of ids) {
      const isNew = !store || !Object.hasOwn(store.deck.slides, id);
      const copy = await read(
        slideFile(id),
        isNew,
        (value) => around && parseDeck({ ...around, slides: { [id]: value } }),
      );
      if (copy) copies.slides.set(id, copy);
    }
  }
  await readSlides(await namesIn(join(dir, 'slides'), '.json'));
  const missing = Object.keys(store?.deck.slides ?? {}).filter(
    (id) => !copies.texts.has(slideFile(id)),
  );
  if (main && missing.length > 0) {
    await new Promise((resolve) => setTimeout(resolve, SAVING));
    await readSlides(missing);
  }
  return copies;
}

/**
 * Brings the files up to the deck. `deck.json` comes last: its version says that
 * every slide of that version has its file, so it waits for one that cannot be
 * written. A file that somebody wrote to since it was read is left for the next time.
 *
 * @param {string} dir
 * @param {Store} store
 * @param {Copies} copies
 */
export async function writeCopies(dir, store, copies) {
  const { deck } = store;

  /**
   * @param {string} file
   * @returns {string | undefined | null} undefined if there is none, null if it cannot be read
   */
  function textNow(file) {
    if (!existsSync(join(dir, file))) return undefined;
    try {
      return new TextDecoder('utf-8', { fatal: true }).decode(readFileSync(join(dir, file)));
    } catch {
      return null;
    }
  }

  /** @param {string} file */
  const isAsRead = (file) => !copies.isBroken(file) && textNow(file) === copies.texts.get(file);

  /**
   * @param {string} file
   * @param {object} value
   */
  async function write(file, value) {
    const text = `${JSON.stringify({ version: store.label(deck.version), ...value }, null, 2)}\n`;
    if (text === copies.texts.get(file) || !isAsRead(file)) return;
    await writeText(join(dir, file), text, pathsOf(dir).draft, () => isAsRead(file));
  }

  for (const [id, slide] of Object.entries(deck.slides)) {
    const copy = copies.slides.get(id);
    const isUpToDate =
      copy &&
      copy.unlock.length === 0 &&
      same(copy.value, slide) &&
      store.isCurrent(id, copy.version);
    if (!isUpToDate) await write(slideFile(id), slide);
  }
  for (const id of copies.slides.keys()) {
    if (!Object.hasOwn(deck.slides, id) && isAsRead(slideFile(id)))
      await removeFile(join(dir, slideFile(id)));
  }
  const shown = copies.main?.version ?? deck.version;
  const isComplete = Object.keys(deck.slides).every((id) =>
    copies.isBroken(slideFile(id))
      ? store.isCurrent(id, shown)
      : textNow(slideFile(id)) !== undefined,
  );
  if (isComplete) await write(MAIN, mainOf(deck));
}
