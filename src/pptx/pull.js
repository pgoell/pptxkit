import { diff, same } from '../deck/index.js';
import { walk, Xml } from '../xml/index.js';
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
const GROUPED =
  'It was put into a group in PowerPoint, which a deck cannot hold. The deck keeps it as it was.';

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

/** @param {Shape} a @param {Shape} b */
const isMarkedSame = (a, b) =>
  a.creationId !== undefined && a.creationId === b.creationId && isAlike(a, b);

/** @type {((a: Shape, b: Shape) => boolean)[]} the surest signs */
const MARKS = [(a, b) => isSameId(a, b) && isMarkedSame(a, b), isMarkedSame];

/** @type {((a: Shape, b: Shape) => boolean)[]} for shapes without an id of their own, on one slide */
const SIGNS = [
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
  for (const [i, id] of Object.keys(after.masters).entries())
    names.set(id, masters[i] ?? crypto.randomUUID());
  const list = (/** @type {Deck} */ deck, /** @type {(id: string) => string | undefined} */ name) =>
    Object.entries(deck.layouts).map(([id, layout], place) => ({
      id,
      place,
      layout,
      master: name(layout.master),
    }));
  const olds = list(before, (id) => id);
  const news = list(after, (id) => names.get(id));
  const found = match(olds, news, [
    (a, b) => a.master === b.master && a.layout.name === b.layout.name && a.place === b.place,
    (a, b) => a.master === b.master && a.layout.name === b.layout.name,
    (a, b) => a.master === b.master && a.place === b.place && olds.length === news.length,
  ]);
  for (const item of news) names.set(item.id, found.get(item)?.id ?? crypto.randomUUID());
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

/**
 * Whether a shape lies in one of these, such as in a new group.
 *
 * @param {Shape[]} groups
 * @returns {(shape: Shape) => boolean}
 */
function liesIn(groups) {
  const marks = new Set();
  const names = new Set();
  for (const { text, scope } of groups) {
    for (const { local, attributes } of walk(new Xml(text, scope).root)) {
      if (local === 'creationId') marks.add(attributes.id);
      if (local === 'cNvPr') names.add(`${attributes.id} ${attributes.name ?? ''}`);
    }
  }
  return ({ creationId, shape, block }) =>
    marks.has(creationId) || names.has(`${shape} ${block.name}`);
}

/** One pull: the file that went out, and the one that came back. */
class Pull {
  /** @type {Loss[]} */
  report = [];
  /** @type {Map<string, string>} the ids that slides of the edited file get */
  #names = new Map();
  /** @type {Map<string, string>} the deck's ids of what went out, by its place in the file */
  #ids;
  /** @type {Map<string, Shape[]>} what went out, by the slide's id in the file */
  #olds = new Map();
  /** @type {Map<string, Shape[]>} what came back */
  #news = new Map();
  /** @type {Map<Shape, Shape>} what each shape that came back was */
  #was = new Map();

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
    this.#matchShapes();
  }

  #matchShapes() {
    const { before, after } = this;
    for (const id of Object.keys(before.deck.slides))
      this.#olds.set(
        id,
        shapesOn(before, id).filter((shape) => this.#idOf(id, shape)),
      );
    const slides = Object.keys(after.deck.slides);
    for (const id of slides) this.#news.set(id, shapesOn(after, id));
    for (const id of slides) this.#match(this.#olds.get(id) ?? [], this.#news.get(id) ?? [], MARKS);
    this.#match([...this.#olds.values()].flat(), [...this.#news.values()].flat(), [isMarkedSame]);
    for (const id of slides) this.#match(this.#olds.get(id) ?? [], this.#news.get(id) ?? [], SIGNS);
  }

  /**
   * @param {Shape[]} olds
   * @param {Shape[]} news
   * @param {((a: Shape, b: Shape) => boolean)[]} signs
   */
  #match(olds, news, signs) {
    const known = new Set(this.#was.values());
    const gone = olds.filter((shape) => !known.has(shape));
    const fresh = news.filter((shape) => !this.#was.has(shape));
    for (const [shape, was] of match(gone, fresh, signs)) this.#was.set(shape, was);
  }

  /** @returns {Matched} */
  get matched() {
    const olds = [...this.#olds.values()].flat();
    const pairs = [...this.#was];
    return {
      shapes: olds.length,
      found: pairs.length,
      creationIds: olds.filter(({ creationId }) => creationId).length,
      kept: pairs.filter(([shape, was]) => was.creationId && shape.creationId === was.creationId)
        .length,
    };
  }

  /**
   * @param {string} slide the id that the exported file gives it
   * @param {{ shape: number, nth: number }} [shape]
   */
  #idOf(slide, shape) {
    const part = this.before.parts.get(slide)?.part;
    return this.#ids.get(`${part} ${shape?.shape} ${shape?.nth}`);
  }

  /** @param {Shape | undefined} shape one that went out */
  #blockOf = (shape) => shape && this.#idOf(shape.slide, shape);

  /** @param {string} id */
  #orderOf = (id) => this.exported.map[id]?.order ?? '';

  /** The deck as both files have it, with the deck's own ids. */
  decks() {
    const { before, after, exported } = this;
    const ranks = new Map(inOrder(before.deck.slides).map(([id], rank) => [id, rank]));
    const isDropped = (/** @type {string} */ id) => ranks.has(id) && !this.#idOf(id);
    const stays = inOrder(after.deck.slides).flatMap(([id]) => (isDropped(id) ? [] : [id]));
    for (const id of stays)
      this.#names.set(id, (ranks.has(id) && this.#idOf(id)) || crypto.randomUUID());
    const frames = nameFrames(before.deck, after.deck);
    const keys = rekey(
      stays.map((id) => {
        const rank = ranks.get(id);
        return rank === undefined ? undefined : { key: this.#orderOf(this.#idOf(id) ?? ''), rank };
      }),
    );
    /** @type {Deck['slides']} */
    const was = {};
    /** @type {Deck['slides']} */
    const is = {};
    for (const id of ranks.keys()) {
      const name = this.#idOf(id);
      if (name) was[name] = this.#before(id, name);
    }
    for (const [i, id] of stays.entries())
      is[this.#names.get(id) ?? id] = this.#after(id, keys[i] ?? '', frames);
    const common = { id: exported.deck, version: exported.version };
    return [
      { ...before.deck, ...common, slides: was },
      { ...after.deck, ...common, ...renameFrames(after.deck, frames), slides: is },
    ];
  }

  /**
   * A block as it went out.
   *
   * @param {Shape} shape
   * @returns {[string, Block]}
   */
  #old(shape) {
    const id = this.#blockOf(shape) ?? shape.id;
    const { src: _src, ...look } = shape.block;
    return [id, { ...look, order: this.#orderOf(id) }];
  }

  /**
   * A slide as it went out.
   *
   * @param {string} id
   * @param {string} name
   * @returns {Slide}
   */
  #before(id, name) {
    const slide = /** @type {Slide} */ (this.before.deck.slides[id]);
    const blocks = (this.#olds.get(id) ?? []).map((shape) => this.#old(shape));
    return { ...slide, order: this.#orderOf(name), blocks: Object.fromEntries(blocks) };
  }

  /**
   * A slide as it came back.
   *
   * @param {string} id
   * @param {string} order
   * @param {Map<string, string>} frames
   * @returns {Slide}
   */
  #after(id, order, frames) {
    const slide = /** @type {Slide} */ (this.after.deck.slides[id]);
    const name = this.#names.get(id) ?? id;
    this.#reportSlide(id, name);
    const shapes = this.#news.get(id) ?? [];
    const stays = shapes.filter((shape) => this.#was.has(shape) || this.#canAdd(shape, name));
    const keys = rekey(
      stays.map((shape) => {
        const was = this.#was.get(shape);
        if (was?.slide !== id) return undefined;
        return { key: this.#orderOf(this.#blockOf(was) ?? ''), rank: was.rank };
      }),
    );
    const blocks = stays.map((shape, i) => {
      const was = this.#was.get(shape);
      const block = this.#blockOf(was);
      const { src: _src, ...look } = shape.block;
      const src = was && was.slide !== id ? this.exported.map[block ?? '']?.src : undefined;
      return [block ?? crypto.randomUUID(), { ...look, ...(src && { src }), order: keys[i] ?? '' }];
    });
    const layout = frames.get(slide.layout) ?? slide.layout;
    const all = { ...Object.fromEntries(blocks), ...Object.fromEntries(this.#grouped(id, name)) };
    return relink({ ...slide, order, layout, blocks: all }, this.#names);
  }

  /**
   * The blocks of a slide that lie in a new group. The deck keeps them: to
   * delete them would lose what they say.
   *
   * @param {string} id
   * @param {string} name
   */
  #grouped(id, name) {
    const found = new Set(this.#was.values());
    const fresh = (this.#news.get(id) ?? []).filter((shape) => !this.#was.has(shape));
    const isIn = liesIn(fresh.filter(({ block }) => block.content.type === 'foreign'));
    const olds = (this.#olds.get(id) ?? []).filter((shape) => !found.has(shape) && isIn(shape));
    return olds.map((shape) => {
      const [block, node] = this.#old(shape);
      const { type, label = type } = node.content;
      this.report.push({ what: label, why: GROUPED, slide: name, block, name: node.name });
      return /** @type {[string, Block]} */ ([block, node]);
    });
  }

  /**
   * @param {string} id
   * @param {string} name
   */
  #reportSlide(id, name) {
    if (!this.before.parts.has(id)) this.report.push({ what: 'slide', why: ADDED, slide: name });
    const plays = (/** @type {Presentation} */ { report }) =>
      report.flatMap(({ what, slide, block }) => (slide === id && !block ? [what] : []));
    const old = plays(this.before);
    for (const what of plays(this.after))
      if (!old.includes(what)) this.report.push({ what, why: UNKNOWN, slide: name });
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
