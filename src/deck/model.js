/**
 * @typedef {null | boolean | number | string | Json[] | { [key: string]: Json }} Json
 * @typedef {{ [key: string]: any }} Fields the fields of a node, also those this version does not know
 *
 * @typedef {{ x: number, y: number, w: number, h: number, rot?: number }} Box pixels on a slide of 1920 x 1080; 1 px is 6350 EMU
 * @typedef {Fields & { order: string, box?: Box, locked?: boolean, content: Fields & { type: string } }} Block no `box`: the layout says where it is
 * @typedef {Fields & { order: string, layout: string, blocks: Record<string, Block>, builds: Record<string, Fields> }} Slide
 * @typedef {Fields & {
 *   schema: 1, id: string, version: number, title: string, size: { w: number, h: number },
 *   theme: Fields, masters: Record<string, Fields>, layouts: Record<string, Fields>, slides: Record<string, Slide>
 * }} Deck
 *
 * @typedef {'deck' | 'masters' | 'layouts' | 'slides' | 'blocks' | 'builds'} Kind
 */

export const SCHEMA = 1;

/** @type {Record<Kind, Kind[]>} */
const CHILDREN = {
  deck: ['masters', 'layouts', 'slides'],
  masters: [],
  layouts: [],
  slides: ['blocks', 'builds'],
  blocks: [],
  builds: [],
};

/** The fields of a deck that only its host sets. */
export const HOST_FIELDS = ['schema', 'id', 'version'];

/** @param {string} name */
export const isKind = (name) => Object.hasOwn(CHILDREN, name);

/** @param {Kind} kind */
export const childrenOf = (kind) => CHILDREN[kind];

/**
 * @param {unknown} value
 * @returns {value is Fields}
 */
export const isObject = (value) =>
  typeof value === 'object' && value !== null && !Array.isArray(value);

/**
 * @param {unknown} a
 * @param {unknown} b
 * @returns {boolean}
 */
export function same(a, b) {
  if (a === b) return true;
  if (Array.isArray(a) && Array.isArray(b)) {
    return a.length === b.length && a.every((value, i) => same(value, b[i]));
  }
  if (!isObject(a) || !isObject(b)) return false;
  const keys = Object.keys(a);
  return (
    keys.length === Object.keys(b).length &&
    keys.every((key) => Object.hasOwn(b, key) && same(a[key], b[key]))
  );
}

/**
 * A copy of `object` with one value set, or removed if `value` is undefined.
 * What lies beside the path is shared with the original.
 *
 * @param {Fields} object
 * @param {string[]} path
 * @param {unknown} value
 * @returns {any}
 */
export function put(object, [key = '', ...rest], value) {
  const copy = { ...object };
  if (rest.length > 0) copy[key] = put(Object.hasOwn(copy, key) ? copy[key] : {}, rest, value);
  else if (value === undefined) delete copy[key];
  else copy[key] = value;
  return copy;
}

/**
 * @param {Fields} object
 * @param {string[]} path
 * @returns {any} undefined if there is nothing
 */
export function at(object, path) {
  /** @type {any} */
  let value = object;
  for (const key of path) {
    if (!isObject(value) || !Object.hasOwn(value, key)) return undefined;
    value = value[key];
  }
  return value;
}

/**
 * Where a node is, such as `['slides', 's1', 'blocks', 'b1']`. The deck itself is `[]`.
 *
 * @param {Deck} deck
 * @param {string} id
 * @returns {string[] | undefined}
 */
export function locate(deck, id) {
  if (id === deck.id) return [];
  for (const kind of childrenOf('deck')) if (Object.hasOwn(deck[kind], id)) return [kind, id];
  for (const [slideId, slide] of Object.entries(deck.slides)) {
    for (const kind of childrenOf('slides')) {
      if (Object.hasOwn(slide[kind], id)) return ['slides', slideId, kind, id];
    }
  }
  return undefined;
}

/** @param {string[]} path what `locate` gave */
export const kindAt = (path) => /** @type {Kind} */ (path.at(-2) ?? 'deck');

/**
 * A node and all nodes in it.
 *
 * @param {Kind} kind
 * @param {string} id
 * @param {Fields} node
 * @returns {Generator<{ kind: Kind, id: string, node: Fields }, void, undefined>}
 */
export function* nodesIn(kind, id, node) {
  yield { kind, id, node };
  for (const child of childrenOf(kind)) {
    const children = at(node, [child]);
    if (!isObject(children)) continue;
    for (const [childId, value] of Object.entries(children)) yield* nodesIn(child, childId, value);
  }
}

const isText = (/** @type {unknown} */ value) => typeof value === 'string';
const isSize = (/** @type {unknown} */ value) => Number.isFinite(value) && Number(value) >= 0;

/** @param {unknown} box */
const isBox = (box) =>
  isObject(box) &&
  Number.isFinite(box.x) &&
  Number.isFinite(box.y) &&
  isSize(box.w) &&
  isSize(box.h) &&
  (box.rot === undefined || Number.isFinite(box.rot));

/** A deck folder writes fields of these names into its files, so a node cannot have its own. */
const isFree = (/** @type {unknown} */ value) => value === undefined;

/** @type {Record<Kind, [field: string, wanted: string, test: (value: unknown) => boolean][]>} */
const RULES = {
  deck: [
    ['title', 'a text', isText],
    ['size', 'a width and a height', (size) => isObject(size) && isSize(size.w) && isSize(size.h)],
    ['theme', 'an object', isObject],
    ['unlock', 'free for use: a deck folder needs the name', isFree],
  ],
  masters: [],
  layouts: [],
  slides: [
    ['order', 'a text', isText],
    ['layout', 'the id of a layout', isText],
    ['version', 'free for use: a deck folder needs the name', isFree],
    ['unlock', 'free for use: a deck folder needs the name', isFree],
  ],
  blocks: [
    ['order', 'a text', isText],
    ['content', 'an object with a type', (content) => isObject(content) && isText(content.type)],
    ['box', 'numbers x, y, w and h, or left out', (box) => box === undefined || isBox(box)],
    [
      'locked',
      'true, false or left out',
      (locked) => locked === undefined || typeof locked === 'boolean',
    ],
  ],
  builds: [],
};

/**
 * Says what is wrong with a node, not counting the nodes in it.
 *
 * @param {Kind} kind
 * @param {unknown} node
 * @returns {string | undefined}
 */
export function problemWith(kind, node) {
  if (!isObject(node)) return 'it is not an object';
  for (const child of childrenOf(kind))
    if (!isObject(node[child])) return `${child} is not an object`;
  const rule = RULES[kind].find(([field, , test]) => !test(at(node, [field])));
  return rule && `${rule[0]} is not ${rule[1]}`;
}

/** @param {string} id */
export const isId = (id) => /^[A-Za-z0-9_-]{1,64}$/.test(id) && id !== '__proto__';

/**
 * Says what is wrong with a node and all nodes in it.
 *
 * @param {Kind} kind
 * @param {string} id
 * @param {unknown} node
 * @param {(id: string) => boolean} isTaken
 * @returns {string | undefined}
 */
export function problemInside(kind, id, node, isTaken) {
  const own = isId(id)
    ? problemWith(kind, node)
    : 'an id has only letters, digits, - and _, and at most 64';
  if (own) return `${kind} ${JSON.stringify(id)}: ${own}`;
  if (isTaken(id)) return `${kind} ${JSON.stringify(id)}: the id is used twice`;
  const seen = new Set([id]);
  const taken = (/** @type {string} */ other) => {
    const known = seen.has(other) || isTaken(other);
    seen.add(other);
    return known;
  };
  for (const child of childrenOf(kind)) {
    for (const [childId, value] of Object.entries(/** @type {Fields} */ (node)[child])) {
      const problem = problemInside(child, childId, value, taken);
      if (problem) return problem;
    }
  }
  return undefined;
}

/** A deck of a format that only a later pptxkit knows. */
export class NewerFormat extends Error {}

/**
 * Checks a deck that comes from outside, such as a file. Fields it does not know stay.
 *
 * @param {unknown} value
 * @returns {Deck}
 */
export function parseDeck(value) {
  if (!isObject(value)) throw new Error('Not a deck: it is not an object');
  if (Number.isInteger(value.schema) && value.schema > SCHEMA) {
    throw new NewerFormat(
      `This deck has format ${value.schema}, and this pptxkit knows up to ${SCHEMA}. Update pptxkit.`,
    );
  }
  if (value.schema !== SCHEMA) throw new Error('Not a deck: it has no known schema');
  if (!Number.isSafeInteger(value.version) || value.version < 0)
    throw new Error('Not a deck: it has no version');
  const problem =
    typeof value.id === 'string'
      ? problemInside('deck', value.id, value, () => false)
      : 'it has no id';
  if (problem) throw new Error(`Not a deck: ${problem}`);
  return /** @type {Deck} */ (value);
}
