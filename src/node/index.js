import { parseDeck, undo } from '../deck/index.js';
import { hasMain, readCopies, slideFile, writeCopies } from './copies.js';
import { withLock } from './files.js';
import { pathsOf, Store } from './store.js';

/**
 * @typedef {import('../deck/index.js').Deck} Deck
 * @typedef {import('../deck/index.js').Tx} Tx
 * @typedef {import('../deck/index.js').Refusal} Refusal
 * @typedef {import('./copies.js').Problem} Problem
 *
 * @typedef {object} Result
 * @property {number} version the deck's version now
 * @property {Refusal[]} refused
 * @property {Problem[]} problems files that cannot be read; they are left as they are
 *
 * @typedef {object} Host a deck that people and agents change at the same time
 * @property {() => Promise<Deck>} read
 * @property {(tx: Tx) => Promise<Result>} apply a transaction with an id seen before lands only once
 * @property {(version: number, actor: string) => Promise<Result>} undo takes back one version
 * @property {() => Promise<Result>} sync takes in what was edited in the files, and says what of it was refused
 */

/**
 * Takes in what people and agents changed in the files since they were written.
 *
 * @param {Store} store
 * @param {import('./copies.js').Copies} copies
 */
async function takeIn(store, copies) {
  const edits = copies.edits(store);
  if (edits.ops.length === 0) return [];
  const result = await store.commit({
    id: crypto.randomUUID(),
    actor: null,
    onStale: 'skip',
    ...edits,
  });
  const isNewSlide = (/** @type {Refusal} */ { op }) => op.t === 'add' && op.in === 'slides';
  for (const { op, message } of result.refused.filter(isNewSlide)) {
    copies.problems.push({ file: slideFile(op.id), message });
  }
  const refused = result.refused.filter((refusal) => !isNewSlide(refusal));
  if (refused.length > 0) await store.noteRefused(refused);
  return refused;
}

/**
 * @param {string} dir
 * @param {Store} store
 * @returns {Host}
 */
function hostOf(dir, store) {
  /**
   * @param {() => Promise<Refusal[]>} [change]
   * @returns {Promise<Result>}
   */
  const run = (change) =>
    withLock(pathsOf(dir).lock, async () => {
      await store.load();
      const copies = await readCopies(dir, store);
      const fromFiles = await takeIn(store, copies);
      try {
        const refused = change ? await change() : fromFiles;
        return { version: store.deck.version, refused, problems: copies.problems };
      } finally {
        await writeCopies(dir, store, copies);
      }
    });

  return {
    async read() {
      await run();
      return structuredClone(store.deck);
    },
    sync: () => run(),
    apply: (tx) =>
      run(async () => {
        if (store.log.some((entry) => entry.tx.id === tx.id)) return [];
        return (await store.commit(tx)).refused;
      }),
    undo: (version, actor) =>
      run(async () => {
        const { tx, refused } = undo(store.deck, store.log, version, actor);
        return [...refused, ...(await store.commit(tx)).refused];
      }),
  };
}

/**
 * Opens a deck folder. A folder with `deck.json` and `slides/` but without
 * `.deck/`, such as one from git, starts a new log.
 *
 * @param {string} dir
 * @returns {Promise<Host>}
 */
export async function openDeck(dir) {
  const store = new Store(dir);
  if (!(await store.exists()) && !(await hasMain(dir))) throw new Error(`No deck in ${dir}`);
  await withLock(pathsOf(dir).lock, async () => {
    if (await store.exists()) return;
    const copies = await readCopies(dir);
    const { main, slides, problems } = copies;
    const [problem] = problems;
    if (problem) throw new Error(`${problem.file}: ${problem.message}`);
    if (!main) return;
    const all = Object.fromEntries([...slides].map(([id, { value }]) => [id, value]));
    const version = Number.parseInt(String(main.label), 10) || 0;
    store.begin(parseDeck({ ...main.value, version, slides: all }));
    await writeCopies(dir, store, copies);
    await store.save();
  });
  const host = hostOf(dir, store);
  await host.sync();
  return host;
}

/**
 * Writes a deck to a folder that has none yet.
 *
 * @param {string} dir
 * @param {Deck} deck
 * @returns {Promise<Host>}
 */
export async function createDeck(dir, deck) {
  const store = new Store(dir);
  await withLock(pathsOf(dir).lock, async () => {
    if ((await store.exists()) || (await readCopies(dir)).texts.size > 0)
      throw new Error(`There already is a deck in ${dir}`);
    store.begin(parseDeck(JSON.parse(JSON.stringify(deck))));
    await store.save();
  });
  return openDeck(dir);
}
