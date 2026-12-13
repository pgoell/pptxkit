import {
  at,
  childrenOf,
  HOST_FIELDS,
  isKind,
  isObject,
  kindAt,
  locate,
  nodesIn,
  problemInside,
  problemWith,
  put,
  same,
} from './model.js';

/**
 * @typedef {import('./model.js').Deck} Deck
 * @typedef {import('./model.js').Kind} Kind
 * @typedef {import('./model.js').Fields} Fields
 *
 * @typedef {{ t: 'set', id: string, path: string, value?: any }} SetOp no `value`: the property goes away
 * @typedef {{ t: 'add', parent: string, in: Kind, id: string, node: Fields }} AddOp
 * @typedef {{ t: 'del', id: string }} DelOp
 * @typedef {(SetOp | AddOp | DelOp) & { base?: number }} Op `base`: what the writer saw, if later than the transaction's base
 */

/**
 * A path as text: `content/paras`. A `/` in a name is written `~1`, and a `~` is `~0`.
 *
 * @param {string[]} path
 */
export const joinPath = (path) =>
  path.map((key) => key.replaceAll('~', '~0').replaceAll('/', '~1')).join('/');

/** @param {string} path */
const splitPath = (path) =>
  path.split('/').map((key) => key.replaceAll('~1', '/').replaceAll('~0', '~'));

/** @param {string} path one of several ways to write it */
const normal = (path) => joinPath(splitPath(path));

const NOT_AN_OPERATION = 'Not an operation: it lacks a field, or has one of the wrong type';

/** @type {Record<Op['t'], string[]>} */
const TEXTS = { set: ['id', 'path'], add: ['parent', 'in', 'id'], del: ['id'] };

/**
 * Says what is wrong with an operation that comes from outside, whatever the deck.
 *
 * @param {Fields} op
 * @returns {string | undefined}
 */
export function malformed(op) {
  const texts = Object.entries(TEXTS).find(([t]) => t === op.t)?.[1];
  const isWhole = texts?.every((name) => typeof op[name] === 'string');
  return isWhole && (op.t !== 'add' || (isKind(op.in) && isObject(op.node)))
    ? undefined
    : NOT_AN_OPERATION;
}

/** An operation that cannot be done on this deck. */
export class Refused extends Error {
  /**
   * @param {'gone' | 'invalid'} why
   * @param {string} message
   */
  constructor(why, message) {
    super(message);
    this.why = why;
  }
}

/**
 * @param {Deck} deck
 * @param {string} id
 */
function mustLocate(deck, id) {
  const place = locate(deck, id);
  if (!place) throw new Refused('gone', `There is no ${JSON.stringify(id)}`);
  return place;
}

/**
 * @param {Deck} deck
 * @param {SetOp} op
 * @returns {{ deck: Deck, inverse: Op }}
 */
function set(deck, { id, path, value }) {
  const place = mustLocate(deck, id);
  const kind = kindAt(place);

  const keys = splitPath(path);
  const first = keys[0] ?? '';
  if (keys.includes('__proto__')) throw new Refused('invalid', `Not a property: ${path}`);
  if (childrenOf(kind).some((child) => child === first)) {
    throw new Refused(
      'invalid',
      `${first} change by adding, deleting or setting the nodes in them`,
    );
  }
  if (kind === 'deck' && HOST_FIELDS.includes(first))
    throw new Refused('invalid', `${first} is not yours to set`);

  const node = at(deck, place);
  let depth = 1;
  while (depth < keys.length && at(node, keys.slice(0, depth)) !== undefined) depth++;
  const parent = depth > 1 ? at(node, keys.slice(0, depth - 1)) : node;
  if (!isObject(parent))
    throw new Refused('invalid', `${path} lies inside a value that has no properties`);
  const before = keys.slice(0, depth);
  const old = at(node, before);

  const next = value === undefined && old === undefined ? node : put(node, keys, value);
  const problem = problemWith(kind, next);
  if (problem) throw new Refused('invalid', `${kind} ${JSON.stringify(id)}: ${problem}`);
  return {
    deck: place.length > 0 ? put(deck, place, next) : /** @type {Deck} */ (next),
    inverse: { t: 'set', id, path: joinPath(before), ...(old !== undefined && { value: old }) },
  };
}

/**
 * @param {Deck} deck
 * @param {AddOp} op
 * @returns {{ deck: Deck, inverse: Op }}
 */
function add(deck, { parent, in: kind, id, node }) {
  const place = mustLocate(deck, parent);
  if (!childrenOf(kindAt(place)).includes(kind)) {
    throw new Refused('invalid', `${JSON.stringify(parent)} holds no ${kind}`);
  }
  const problem = problemInside(kind, id, node, (other) => locate(deck, other) !== undefined);
  if (problem) throw new Refused('invalid', problem);
  return { deck: put(deck, [...place, kind, id], node), inverse: { t: 'del', id } };
}

/**
 * @param {Deck} deck
 * @param {DelOp} op
 * @returns {{ deck: Deck, inverse: Op }}
 */
function del(deck, { id }) {
  const place = mustLocate(deck, id);
  if (place.length === 0) throw new Refused('invalid', 'A deck cannot delete itself');
  const parent = place.length === 2 ? deck.id : /** @type {string} */ (place[1]);
  return {
    deck: put(deck, place, undefined),
    inverse: { t: 'add', parent, in: kindAt(place), id, node: at(deck, place) },
  };
}

/**
 * Does one operation, without asking who may. Throws `Refused`.
 *
 * @param {Deck} deck
 * @param {Op} op
 * @returns {{ deck: Deck, inverse: Op }}
 */
export function perform(deck, op) {
  if (op.t === 'set') return set(deck, op);
  if (op.t === 'add') return add(deck, op);
  if (op.t === 'del') return del(deck, op);
  throw new Refused('invalid', NOT_AN_OPERATION);
}

/**
 * The nodes an operation changes: one for a set, and all that go for a delete.
 *
 * @param {Deck} deck
 * @param {Op} op
 * @returns {{ kind: Kind, id: string, node: Fields }[]}
 */
export function changedBy(deck, op) {
  const place = op.t === 'add' ? undefined : locate(deck, op.id);
  if (!place) return [];
  const node = at(deck, place);
  const kind = kindAt(place);
  return op.t === 'set' ? [{ kind, id: op.id, node }] : [...nodesIn(kind, op.id, node)];
}

/**
 * @param {Deck} deck
 * @param {Op} op
 */
export function changesNothing(deck, op) {
  const place = op.t === 'set' ? locate(deck, op.id) : undefined;
  return (
    place !== undefined && op.t === 'set' && same(at(at(deck, place), splitPath(op.path)), op.value)
  );
}

/**
 * Whether two operations change the same thing: one property, a property and
 * one inside it, or a node and something in the node.
 *
 * @param {Op} op the one to judge
 * @param {Set<string>} ids the nodes that `op` changes
 * @param {Op} other one that was done before
 */
export function collide(op, ids, other) {
  if (op.t === 'add') return false;
  if (other.t === 'add') {
    return [...nodesIn(other.in, other.id, other.node)].some(({ id }) => ids.has(id));
  }
  if (!ids.has(other.id)) return false;
  if (op.t === 'del' || other.t === 'del') return true;
  const [mine, theirs] = [`${normal(op.path)}/`, `${normal(other.path)}/`];
  return mine.startsWith(theirs) || theirs.startsWith(mine);
}
