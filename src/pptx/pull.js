import { diff, same } from '../deck/index.js';
import { inOrder, rekey } from './order.js';
import { readPresentation } from './read.js';

/**
 * @typedef {import('../deck/index.js').Deck} Deck
 * @typedef {import('../deck/index.js').Tx} Tx
 * @typedef {import('../deck/model.js').Slide} Slide
 * @typedef {import('../deck/model.js').Block} Block
 * @typedef {import('../deck/model.js').Fields} Fields
 * @typedef {import('./export/index.js').Exported} Exported
 * @typedef {import('./read.js').Assets} Assets
 * @typedef {import('./read.js').Loss} Loss
 * @typedef {import('./read.js').Presentation} Presentation
 *
 * @typedef {object} Matched how much of the exported file was found in the edited one
 * @property {number} shapes the shapes that went out
 * @property {number} found those that came back
 * @property {number} creationIds the shapes that went out with a creation id
 * @property {number} kept those that came back with the same one
 */

const ADDED =
  'It was added in PowerPoint. The deck takes over only what it knows, so an export from the deck looks plainer.';
const UNKNOWN = 'It was added in PowerPoint, and a deck cannot hold it.';

/**
 * Finds for each new item the old one that it is. The surest sign goes first.
 *
 * @template T
 * @param {T[]} olds
 * @param {T[]} news
 * @param {((a: T, b: T) => boolean)[]} signs
 * @returns {Map<T, T>} the old one of each new one
 */
function match(olds, news, signs) {
  /** @type {Map<T, T>} */
  const found = new Map();
  const left = new Set(olds);
  for (const isSame of signs) {
    for (const item of news) {
      if (found.has(item)) continue;
      const old = [...left].find((each) => isSame(each, item));
      if (!old) continue;
      found.set(item, old);
      left.delete(old);
    }
  }
  return found;
}

/**
 * The shapes of a slide, with what they can be told by.
 *
 * @param {Presentation} file
 * @param {string} slide
 */
const shapesOn = (file, slide) =>
  inOrder(file.deck.slides[slide]?.blocks ?? {}).map(([id, block], rank) => ({
    id,
    block,
    rank,
    .../** @type {import('./read.js').ReadShape} */ (file.shapes.get(id)),
  }));

/** @typedef {ReturnType<typeof shapesOn>[number]} Shape */

/** @param {Shape} a @param {Shape} b */
const isAlike = (a, b) =>
  a.block.content.type === b.block.content.type && a.block.content.label === b.block.content.label;

/** @param {Shape} a @param {Shape} b */
const isSamePlace = (a, b) =>
  isAlike(a, b) && same(a.block.box, b.block.box) && same(a.block.slot, b.block.slot);

/** @param {Shape} a @param {Shape} b */
const isSameId = (a, b) => a.shape === b.shape && a.nth === b.nth;

/** @param {Shape} a @param {Shape} b */
const canBeSame = (a, b) => a.creationId === undefined || b.creationId === undefined;

/** @type {((a: Shape, b: Shape) => boolean)[]} */
const SIGNS = [
  (a, b) => a.creationId !== undefined && a.creationId === b.creationId,
  (a, b) => isSameId(a, b) && isAlike(a, b) && canBeSame(a, b),
  (a, b) => isSameId(a, b) && isSamePlace(a, b),
  (a, b) => isSamePlace(a, b) && canBeSame(a, b),
];

/**
 * Gives each master and layout of the edited file the id it had. PowerPoint
 * renames their parts when it saves.
 *
 * @param {Deck} before
 * @param {Deck} after
 */
function nameFrames(before, after) {
  /** @type {Map<string, string>} */
  const names = new Map();
  const masters = Object.keys(before.masters);
  for (const [i, id] of Object.keys(after.masters).entries()) names.set(id, masters[i] ?? id);
  const list = (/** @type {Deck} */ deck, /** @type {(id: string) => string | undefined} */ name) =>
    Object.entries(deck.layouts).map(([id, layout], place) => ({
      id,
      place,
      layout,
      master: name(layout.master),
    }));
  const olds = list(before, (id) => id);
  const found = match(
    olds,
    list(after, (id) => names.get(id)),
    [
      (a, b) => a.master === b.master && a.layout.name === b.layout.name && a.place === b.place,
      (a, b) => a.master === b.master && a.layout.name === b.layout.name,
      (a, b) => a.master === b.master && a.place === b.place,
    ],
  );
  for (const [item, old] of found) names.set(item.id, old.id);
  return names;
}

/**
 * @param {Deck} deck
 * @param {Map<string, string>} names
 * @returns {Pick<Deck, 'masters' | 'layouts'>}
 */
const renameFrames = (deck, names) => ({
  masters: Object.fromEntries(
    Object.entries(deck.masters).map(([id, master]) => [names.get(id) ?? id, master]),
  ),
  layouts: Object.fromEntries(
    Object.entries(deck.layouts).map(([id, layout]) => [
      names.get(id) ?? id,
      { ...layout, master: names.get(layout.master) ?? layout.master },
    ]),
  ),
});

/**
 * A value with the ids of slides in its links changed.
 *
 * @param {any} value
 * @param {Map<string, string>} names
 * @returns {any}
 */
function relink(value, names) {
  if (Array.isArray(value)) return value.map((each) => relink(each, names));
  if (typeof value !== 'object' || value === null) return value;
  return Object.fromEntries(
    Object.entries(value).map(([key, each]) => {
      const slide =
        key === 'link' && String(each).startsWith('#') && names.get(String(each).slice(1));
      return [key, slide ? `#${slide}` : relink(each, names)];
    }),
  );
}

/** One pull: the file that went out, and the one that came back. */
class Pull {
  /** @type {Loss[]} */
  report = [];
  /** @type {Matched} */
  matched = { shapes: 0, found: 0, creationIds: 0, kept: 0 };
  /** @type {Map<string, string>} the ids that slides of the edited file get */
  #names = new Map();
  /** @type {Map<string, string>} the deck's ids of what went out, by its place in the file */
  #ids;

  /**
   * @param {Exported} exported
   * @param {Presentation} before
   * @param {Presentation} after
   */
  constructor(exported, before, after) {
    this.exported = exported;
    this.before = before;
    this.after = after;
    this.#ids = new Map(
      Object.entries(exported.map).map(([id, { part, shape, nth }]) => [
        `${part} ${shape} ${nth}`,
        id,
      ]),
    );
  }

  /**
   * @param {string} slide the id that the exported file gives it
   * @param {{ shape: number, nth: number }} [shape]
   */
  #idOf(slide, shape) {
    const part = this.before.parts.get(slide)?.part;
    return this.#ids.get(`${part} ${shape?.shape} ${shape?.nth}`);
  }

  /** @param {string} id */
  #orderOf = (id) => this.exported.map[id]?.order ?? '';

  /** The deck as both files have it, with the deck's own ids. */
  decks() {
    const { before, after, exported } = this;
    const slides = inOrder(before.deck.slides).map(([id, slide], rank) => ({ id, slide, rank }));
    const news = inOrder(after.deck.slides).map(([id, slide], rank) => ({ id, slide, rank }));
    const found = match(slides, news, [(a, b) => a.id === b.id]);
    for (const item of news) {
      const old = found.get(item);
      this.#names.set(item.id, old ? (this.#idOf(old.id) ?? item.id) : crypto.randomUUID());
    }
    const frames = nameFrames(before.deck, after.deck);
    const stays = news.filter((item) => !found.has(item) || this.#idOf(found.get(item)?.id ?? ''));
    const keys = rekey(
      stays.map((item) => {
        const old = found.get(item);
        return old && { key: this.#orderOf(this.#idOf(old.id) ?? ''), rank: old.rank };
      }),
    );
    /** @type {Deck['slides']} */
    const was = {};
    /** @type {Deck['slides']} */
    const is = {};
    for (const { id } of slides) {
      const name = this.#idOf(id);
      if (name) was[name] = this.#was(id, name);
    }
    for (const [i, item] of stays.entries()) {
      const name = this.#names.get(item.id) ?? item.id;
      is[name] = this.#is(item.id, found.get(item)?.id, name, keys[i] ?? '', frames);
    }
    const common = { id: exported.deck, version: exported.version };
    return [
      { ...before.deck, ...common, slides: was },
      { ...after.deck, ...common, ...renameFrames(after.deck, frames), slides: is },
    ];
  }

  /**
   * A slide as it went out.
   *
   * @param {string} id
   * @param {string} name
   * @returns {Slide}
   */
  #was(id, name) {
    const slide = /** @type {Slide} */ (this.before.deck.slides[id]);
    /** @type {Slide['blocks']} */
    const blocks = {};
    for (const shape of shapesOn(this.before, id)) {
      const block = this.#idOf(id, shape);
      if (!block) continue;
      const { src: _src, ...look } = shape.block;
      blocks[block] = { ...look, order: this.#orderOf(block) };
      this.matched.shapes++;
      if (shape.creationId) this.matched.creationIds++;
    }
    return { ...slide, order: this.#orderOf(name), blocks };
  }

  /**
   * A slide as it came back.
   *
   * @param {string} id
   * @param {string | undefined} old
   * @param {string} name
   * @param {string} order
   * @param {Map<string, string>} frames
   * @returns {Slide}
   */
  #is(id, old, name, order, frames) {
    const slide = /** @type {Slide} */ (this.after.deck.slides[id]);
    const shapes = shapesOn(this.after, id);
    const found = match(old === undefined ? [] : shapesOn(this.before, old), shapes, SIGNS);
    const idOf = (/** @type {Shape | undefined} */ shape) =>
      shape && old !== undefined ? this.#idOf(old, shape) : undefined;
    for (const [shape, was] of found) {
      if (!idOf(was)) continue;
      this.matched.found++;
      if (was.creationId && was.creationId === shape.creationId) this.matched.kept++;
    }
    if (old === undefined) this.report.push({ what: 'slide', why: ADDED, slide: name });
    const stays = shapes.filter((shape) =>
      found.has(shape) ? idOf(found.get(shape)) : this.#canAdd(shape, name),
    );
    const keys = rekey(
      stays.map((shape) => {
        const was = found.get(shape);
        return was && { key: this.#orderOf(idOf(was) ?? ''), rank: was.rank };
      }),
    );
    const blocks = stays.map((shape, i) => {
      const { src: _src, ...look } = shape.block;
      return [idOf(found.get(shape)) ?? crypto.randomUUID(), { ...look, order: keys[i] ?? '' }];
    });
    const layout = frames.get(slide.layout) ?? slide.layout;
    return relink({ ...slide, order, layout, blocks: Object.fromEntries(blocks) }, this.#names);
  }

  /**
   * @param {Shape} shape
   * @param {string} slide
   */
  #canAdd({ block }, slide) {
    const isKnown = block.content.type !== 'foreign';
    const what = isKnown ? block.content.type : block.content.label;
    this.report.push({ what, why: isKnown ? ADDED : UNKNOWN, slide, name: block.name });
    return isKnown;
  }
}

/**
 * Reads a file that was edited in PowerPoint, and says what was edited as one
 * transaction. It builds on the version that was exported, so it merges with
 * what others have changed since.
 *
 * It sees what a deck can hold. A new colour inside a chart, for one, it does
 * not see.
 *
 * @param {Exported} exported what `exportPptx` gave
 * @param {Uint8Array} edited
 * @returns {Promise<{ tx: Tx, assets: Assets, report: Loss[], matched: Matched }>} `assets` has the pictures that are new
 */
export async function pull(exported, edited) {
  const before = await readPresentation(exported.file);
  const after = await readPresentation(edited);
  const job = new Pull(exported, before, after);
  const [was, is] = job.decks();
  const ops = diff(/** @type {Deck} */ (was), /** @type {Deck} */ (is));
  /** @type {Assets} */
  const assets = {};
  const known = new Set(before.pictures.values());
  for (const [part, name] of after.pictures)
    if (!known.has(name)) assets[name] = await after.pptx.read(part);
  const { version: base } = exported;
  const tx = {
    id: crypto.randomUUID(),
    actor: null,
    base,
    ops,
    onStale: /** @type {const} */ ('skip'),
  };
  return { tx, assets, report: job.report, matched: job.matched };
}
