import { locate, nodesIn } from './model.js';
import { changedBy, changesNothing, collide, perform, Refused } from './operations.js';

export { diff } from './diff.js';
export { parseDeck, same } from './model.js';

/**
 * @typedef {import('./model.js').Deck} Deck
 * @typedef {import('./model.js').Slide} Slide
 * @typedef {import('./model.js').Block} Block
 * @typedef {import('./operations.js').Op} Op
 *
 * @typedef {object} Tx
 * @property {string} id a fresh one for each transaction
 * @property {string | null} actor null if nobody knows, as for a file: then every earlier writer counts as someone else
 * @property {number} base the version the writer saw
 * @property {Op[]} ops
 * @property {string[]} [unlock] locked blocks that this may change
 * @property {'refuse' | 'skip'} onStale on a refusal: drop the whole transaction, or only that operation
 * @property {number} [undoes] the version that this takes back in full
 *
 * @typedef {{ version: number, tx: Tx, inverse: Op[] }} Entry one line of a deck's log: what landed, and what takes it back
 * @typedef {{ op: Op, why: 'stale' | 'locked' | 'gone' | 'invalid', message: string, by?: string | null }} Refusal
 */

/**
 * @param {Deck} deck
 * @param {Op} op
 * @param {string[]} unlock
 * @param {Entry[]} others
 * @returns {Refusal | undefined}
 */
function objection(deck, op, unlock, others) {
  const nodes = changedBy(deck, op);
  const locked = nodes.find(
    ({ kind, id, node }) => kind === 'blocks' && node.locked === true && !unlock.includes(id),
  );
  if (locked) {
    return {
      op,
      why: 'locked',
      message: `${JSON.stringify(locked.id)} is locked. Name it in unlock to change it.`,
    };
  }
  const ids = new Set(nodes.map(({ id }) => id));
  const clash = others.findLast(({ tx }) => tx.ops.some((other) => collide(op, ids, other)));
  if (!clash) return undefined;
  const by = clash.tx.actor;
  return {
    op,
    why: 'stale',
    message: `Changed in version ${clash.version} by ${by ?? 'someone'}`,
    by,
  };
}

/**
 * The log's entries after a version, checked to be all of them.
 *
 * @param {Deck} deck
 * @param {Entry[]} log
 * @param {number} version
 */
function entriesAfter(deck, log, version) {
  if (!Number.isInteger(version) || version < 0 || version > deck.version) {
    throw new Error(
      `The deck has version ${deck.version}, so nothing can build on version ${version}`,
    );
  }
  const later = log.filter((entry) => entry.version > version && entry.version <= deck.version);
  if (
    later.some((entry, i) => entry.version !== version + 1 + i) ||
    later.length !== deck.version - version
  ) {
    throw new Error(`The log does not hold every change after version ${version}`);
  }
  return later;
}

/**
 * Makes a change. Every change to a deck goes through here: a drag, an edited
 * file, an agent's call, a file that comes back from PowerPoint.
 *
 * An operation is refused if someone else has changed the same property since
 * `tx.base`, if its block is locked, if its node is gone, or if the deck would
 * break. Neither `deck` nor `tx` is changed.
 *
 * @param {Deck} deck
 * @param {Tx} tx
 * @param {Entry[]} [log] the entries after `tx.base`; more do no harm
 * @returns {{ deck: Deck, entry?: Entry, refused: Refusal[] }} no `entry`: nothing changed
 */
export function apply(deck, tx, log = []) {
  /** @type {Tx} */
  const own = JSON.parse(JSON.stringify(tx));
  const others = entriesAfter(deck, log, own.base).filter(
    (entry) => own.actor === null || entry.tx.actor !== own.actor,
  );
  let next = deck;
  /** @type {Refusal[]} */
  const refused = [];
  /** @type {Op[]} */
  const landed = [];
  /** @type {Op[]} */
  const inverse = [];
  for (const op of own.ops) {
    if (changesNothing(next, op)) continue;
    const no = objection(next, op, own.unlock ?? [], others);
    if (no) {
      refused.push(no);
      continue;
    }
    try {
      const done = perform(next, op);
      next = done.deck;
      landed.push(op);
      inverse.unshift(done.inverse);
    } catch (error) {
      if (!(error instanceof Refused)) throw error;
      refused.push({ op, why: error.why, message: error.message });
    }
  }
  if (landed.length === 0 || (refused.length > 0 && own.onStale !== 'skip'))
    return { deck, refused };
  const version = deck.version + 1;
  return {
    deck: { ...next, version },
    entry: { version, tx: { ...own, ops: landed }, inverse },
    refused,
  };
}

/**
 * The entries whose effect is still there: an entry that a later one took back
 * is out, and so is the one that took it back.
 *
 * @param {Entry[]} later
 */
function standing(later) {
  const undone = new Set();
  /** @type {Entry[]} */
  const left = [];
  for (const entry of later.toReversed()) {
    if (undone.has(entry.version)) continue;
    if (later.some(({ version }) => version === entry.tx.undoes)) undone.add(entry.tx.undoes);
    else left.unshift(entry);
  }
  return left;
}

/** @param {Op | undefined} op */
const idsAdded = (op) =>
  op?.t === 'add' ? [...nodesIn(op.in, op.id, op.node)].map(({ id }) => id) : [];

/**
 * The nodes that an entry made, without those it only moved.
 *
 * @param {Entry} entry
 */
function madeBy({ tx, inverse }) {
  const made = new Set();
  const moved = new Set();
  for (const [i, op] of tx.ops.entries()) {
    for (const id of idsAdded(op)) if (!moved.has(id)) made.add(id);
    for (const id of idsAdded(inverse.at(-1 - i))) if (!made.has(id)) moved.add(id);
  }
  return made;
}

/**
 * What takes an entry back. A node that the entry made goes as a whole or stays
 * as a whole, so nothing here changes the inside of one.
 *
 * @param {Deck} deck
 * @param {Entry} entry
 */
function wayBack(deck, entry) {
  const made = madeBy(entry);
  return entry.inverse.filter((op) => {
    if (!made.has(op.id)) return true;
    const place = op.t === 'del' ? locate(deck, op.id) : undefined;
    return place !== undefined && !made.has(place.at(-3) ?? '');
  });
}

/**
 * The transaction that takes back an earlier one. It leaves alone what anybody
 * has changed since, and lists that as refused.
 *
 * @param {Deck} deck
 * @param {Entry[]} log
 * @param {number} version the one to take back
 * @param {string | null} actor who asks
 * @returns {{ tx: Tx, refused: Refusal[] }}
 */
export function undo(deck, log, version, actor) {
  const entry = log.find((each) => each.version === version);
  if (!entry) throw new Error(`The log has no version ${version}`);
  const others = standing(entriesAfter(deck, log, version));
  /** @type {Op[]} */
  const ops = [];
  /** @type {Refusal[]} */
  const refused = [];
  const unlock = new Set(entry.tx.unlock);
  for (const op of wayBack(deck, entry)) {
    const ids = changedBy(deck, op).map(({ id }) => id);
    const no = objection(deck, op, ids, others);
    if (no) refused.push(no);
    else ops.push(op);
    if (op.t === 'del' || (op.t === 'set' && op.path === 'locked'))
      for (const id of ids) unlock.add(id);
  }
  const tx = { id: crypto.randomUUID(), actor, base: deck.version, ops, unlock: [...unlock] };
  return {
    tx: { ...tx, onStale: 'refuse', ...(refused.length === 0 && { undoes: version }) },
    refused,
  };
}

/**
 * The deck before each entry of the log, newest entry first. What an entry did
 * not touch is the same object before and after.
 *
 * @param {Deck} deck
 * @param {Entry[]} log
 * @param {number} version where to stop
 * @returns {Generator<Deck, void, undefined>}
 */
export function* history(deck, log, version) {
  let past = deck;
  for (const entry of entriesAfter(deck, log, version).reverse()) {
    for (const op of entry.inverse) past = perform(past, op).deck;
    past = { ...past, version: entry.version - 1 };
    yield past;
  }
}

/**
 * The deck as it was at an earlier version.
 *
 * @param {Deck} deck
 * @param {Entry[]} log
 * @param {number} version
 * @returns {Deck}
 */
export const rewind = (deck, log, version) => [deck, ...history(deck, log, version)].at(-1) ?? deck;

/**
 * The deck after entries that landed on it before.
 *
 * @param {Deck} deck
 * @param {Entry[]} entries
 * @returns {Deck}
 */
export function replay(deck, entries) {
  let next = deck;
  for (const { version, tx } of entries) {
    if (version <= next.version) continue;
    if (version !== next.version + 1)
      throw new Error(`The log jumps from version ${next.version} to ${version}`);
    for (const op of tx.ops) next = perform(next, op).deck;
    next = { ...next, version };
  }
  return next;
}
