import { at, childrenOf, HOST_FIELDS, isObject, same } from './model.js';
import { joinPath } from './operations.js';

/**
 * @typedef {import('./model.js').Deck} Deck
 * @typedef {import('./model.js').Fields} Fields
 * @typedef {import('./model.js').Kind} Kind
 * @typedef {import('./operations.js').Op} Op
 */

/** A drag sets all of a box, so that two people never give one block half of each other's place. */
const WHOLE = ['box'];

/**
 * @param {string[]} path
 * @param {unknown} before
 * @param {unknown} after
 */
function canMerge(path, before, after) {
  if (!isObject(after) || WHOLE.includes(joinPath(path))) return false;
  if ([before, after].some((side) => isObject(side) && Object.hasOwn(side, '__proto__')))
    return false;
  if (before === undefined) return after.type === undefined && Object.keys(after).length > 0;
  return isObject(before) && before.type === after.type;
}

/**
 * @param {string} id
 * @param {string[]} path
 * @param {Fields} a
 * @param {Fields} b
 * @param {string[]} skip
 * @returns {Generator<Op, void, undefined>}
 */
function* properties(id, path, a, b, skip) {
  for (const key of new Set([...Object.keys(a), ...Object.keys(b)])) {
    const [before, after] = [at(a, [key]), at(b, [key])];
    if (skip.includes(key) || same(before, after)) continue;
    const here = [...path, key];
    if (canMerge(here, before, after)) yield* properties(id, here, before ?? {}, after, []);
    else yield { t: 'set', id, path: joinPath(here), ...(after !== undefined && { value: after }) };
  }
}

/**
 * @param {Kind} kind
 * @param {string} id
 * @param {Fields} a
 * @param {Fields} b
 * @returns {Generator<Op, void, undefined>}
 */
function* changes(kind, id, a, b) {
  const own = kind === 'deck' ? HOST_FIELDS : [];
  yield* properties(id, [], a, b, [...own, ...childrenOf(kind)]);
  for (const child of childrenOf(kind)) {
    for (const [childId, node] of Object.entries(b[child])) {
      if (Object.hasOwn(a[child], childId)) yield* changes(child, childId, a[child][childId], node);
      else yield { t: 'add', parent: id, in: child, id: childId, node };
    }
    for (const childId of Object.keys(a[child])) {
      if (!Object.hasOwn(b[child], childId)) yield { t: 'del', id: childId };
    }
  }
}

/**
 * The operations that turn `base` into `edited`. Version and format are the
 * host's, so a difference there is no change.
 *
 * @param {Deck} base
 * @param {Deck} edited
 * @returns {Op[]}
 */
export function diff(base, edited) {
  if (base.id !== edited.id) throw new Error('These are two decks, not two states of one');
  const ops = [...changes('deck', base.id, base, edited)];
  return [...ops.filter(({ t }) => t === 'del'), ...ops.filter(({ t }) => t !== 'del')];
}
