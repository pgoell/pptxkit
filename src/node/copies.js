import { join } from 'node:path';
import { parseDeck, same } from '../deck/index.js';
import { namesIn, readText, removeFile, writeText } from './files.js';
import { pathsOf } from './store.js';

/**
 * @typedef {import('../deck/index.js').Deck} Deck
 * @typedef {import('./store.js').Store} Store
 *
 * @typedef {{ file: string, message: string }} Problem
 * @typedef {{ version: number, value: any, unlock: string[] }} Copy what a file says, and the version it was written from
 */

const MAIN = 'deck.json';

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
  /** @type {Problem[]} */
  problems = [];
  /** @type {Map<string, string>} */
  texts = new Map();

  /** The locked blocks that the files say they want to change. */
  get unlock() {
    return [
      ...(this.main?.unlock ?? []),
      ...[...this.slides.values()].flatMap(({ unlock }) => unlock),
    ];
  }

  /** @param {string} file */
  isBroken = (file) => this.problems.some((problem) => problem.file === file);

  /**
   * The edited decks, each with the version it was edited from.
   *
   * @param {Store} store
   * @returns {Map<number, Deck>}
   */
  edits(store) {
    const { deck } = store;
    /** @type {Map<number, Deck>} */
    const edited = new Map();

    /**
     * @param {string} id
     * @param {number} version
     * @param {(deck: Deck) => Deck} change
     */
    const edit = (id, version, change) => {
      const base = store.isCurrent(id, version) ? deck.version : version;
      edited.set(base, change(edited.get(base) ?? store.at(base)));
    };

    const { main } = this;
    if (main && !same(main.value, mainOf(deck))) {
      edit('', main.version, ({ slides, version }) => ({ ...main.value, slides, version }));
    }
    for (const [id, { version, value }] of this.slides) {
      if (same(value, deck.slides[id])) continue;
      edit(id, version, (past) => ({ ...past, slides: { ...past.slides, [id]: value } }));
    }
    if (main) {
      for (const id of Object.keys(deck.slides)) {
        if (this.texts.has(slideFile(id))) continue;
        edit(id, main.version, ({ slides: { [id]: _gone, ...slides }, ...past }) => ({
          ...past,
          slides,
        }));
      }
    }
    return new Map([...edited].sort(([a], [b]) => b - a));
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
   * @param {(value: any) => unknown} check throws if the value cannot be part of the deck
   * @returns {Promise<Copy | undefined>}
   */
  async function read(file, check) {
    const text = await readText(join(dir, file));
    if (text === undefined) return undefined;
    copies.texts.set(file, text);
    try {
      const json = JSON.parse(text);
      const { version = store?.deck.version ?? 0, unlock = [], ...value } = json;
      if (!Number.isInteger(version) || version < 0 || (store && version > store.deck.version)) {
        throw new Error(`It says version ${version}, and the deck has ${store?.deck.version}`);
      }
      if (!Array.isArray(unlock)) throw new Error('unlock is not a list of ids');
      check(value);
      return { version, value, unlock };
    } catch (error) {
      copies.problems.push({ file, message: /** @type {Error} */ (error).message });
      return undefined;
    }
  }

  const main = await read(MAIN, (value) => {
    parseDeck({ ...value, version: 0, slides: {} });
    if (store && value.id !== store.deck.id) throw new Error('It belongs to another deck');
  });
  if (main) copies.main = main;
  const around = store?.deck ?? (main && { ...main.value, version: 0 });
  for (const id of await namesIn(join(dir, 'slides'), '.json')) {
    const copy = await read(
      slideFile(id),
      (value) => around && parseDeck({ ...around, slides: { [id]: value } }),
    );
    if (copy) copies.slides.set(id, copy);
  }
  return copies;
}

/**
 * Brings the files up to the deck. `deck.json` comes last: its version says that
 * every slide of that version has its file. A file that somebody wrote to since
 * it was read is left for the next time.
 *
 * @param {string} dir
 * @param {Store} store
 * @param {Copies} copies
 */
export async function writeCopies(dir, store, copies) {
  const { deck } = store;

  /** @param {string} file */
  const isOurs = async (file) =>
    !copies.isBroken(file) && (await readText(join(dir, file))) === copies.texts.get(file);

  /**
   * @param {string} file
   * @param {object} value
   */
  async function write(file, value) {
    const { version } = deck;
    const text = `${JSON.stringify({ version, ...value }, null, 2)}\n`;
    if (text !== copies.texts.get(file) && (await isOurs(file)))
      await writeText(join(dir, file), text, pathsOf(dir).draft);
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
    if (!Object.hasOwn(deck.slides, id) && (await isOurs(slideFile(id))))
      await removeFile(join(dir, slideFile(id)));
  }
  await write(MAIN, mainOf(deck));
}
