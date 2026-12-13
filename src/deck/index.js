import { diff } from './diff.js';
import { nodesIn } from './model.js';
import { changedBy, changesNothing, collide, malformed, perform, Refused } from './operations.js';

export { isObject, NewerFormat, parseDeck, same } from './model.js';
export { diff };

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
 * @property {'refuse' | 'skip'} onStale on a refusal: drop the whole transaction, or only that operation and the other half of its move
 * @property {number} [undoes] the version that this takes back in full
 *
 * @typedef {{ version: number, tx: Tx, inverse: Op[] }} Entry one line of a deck's log: what landed, and what takes it back
 * @typedef {{ op: Op, why: 'stale' | 'locked' | 'gone' | 'invalid', message: string, by?: string | null }} Refusal
 */

/**
 * @param {Deck} start the deck before the transaction: it decides what is locked
 * @param {Op} op
 * @param {Set<string>} unlock
 * @returns {Refusal | undefined}
 */
function lockOn(start, op, unlock) {
  const locked = changedBy(start, op).find(
    ({ kind, id, node }) => kind === 'blocks' && node.locked === true && !unlock.has(id),
  );
  if (!locked) return undefined;
  const message = `${JSON.stringify(locked.id)} is locked. Name it in unlock to change it.`;
  return { op, why: 'locked', message };
}

/**
 * @param {Deck} deck
 * @param {Op} op
 * @param {Entry[]} others
 * @returns {Refusal | undefined}
 */
function clashWith(deck, op, others) {
  const ids = new Set(changedBy(deck, op).map(({ id }) => id));
  const clash = others.findLast(
    ({ version, tx }) =>
      version > (op.base ?? 0) && tx.ops.some((other) => collide(op, ids, other)),
  );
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
 * @param {Deck} start
 * @param {Op[]} ops
 * @param {Set<string>} unlock
 * @param {Entry[]} others
 * @param {Map<Op, Refusal>} banned refused before anything is tried
 */
function attempt(start, ops, unlock, others, banned) {
  let deck = start;
  /** @type {Map<Op, Refusal>} */
  const refused = new Map();
  /** @type {Op[]} */
  const landed = [];
  /** @type {Op[]} */
  const inverse = [];
  for (const op of ops) {
    if (!banned.has(op) && changesNothing(deck, op)) continue;
    const no = banned.get(op) ?? lockOn(start, op, unlock) ?? clashWith(deck, op, others);
    if (no) {
      refused.set(op, no);
      continue;
    }
    try {
      const done = perform(deck, op);
      deck = done.deck;
      landed.push(op);
      inverse.unshift(done.inverse);
    } catch (error) {
      if (!(error instanceof Refused)) throw error;
      refused.set(op, { op, why: error.why, message: error.message });
    }
  }
  return { deck, landed, inverse, refused };
}

/**
 * The ids of the nodes that an add or a delete is about.
 *
 * @param {Deck} deck
 * @param {Op} op
 */
function idsIn(deck, op) {
  const nodes = op.t === 'add' ? [...nodesIn(op.in, op.id, op.node)] : changedBy(deck, op);
  return [op.id, ...nodes.map(({ id }) => id)];
}

/**
 * The deletes and adds that together move a node to another place.
 *
 * @param {Deck} deck
 * @param {Op[]} ops
 * @returns {[Op, Op][]}
 */
function movesIn(deck, ops) {
  const gone = ops
    .filter(({ t }) => t === 'del')
    .map((op) => ({ op, ids: new Set(idsIn(deck, op)) }));
  return ops.flatMap((add) => {
    if (add.t !== 'add') return [];
    const ids = idsIn(deck, add);
    return gone
      .filter((del) => ids.some((id) => del.ids.has(id)))
      .map(({ op }) => /** @type {[Op, Op]} */ ([op, add]));
  });
}

/**
 * The moves that had one half refused, with the same refusal for both halves.
 *
 * @param {[Op, Op][]} moves
 * @param {Map<Op, Refusal>} refused
 * @returns {[Op, Refusal][]}
 */
const brokenMoves = (moves, refused) =>
  moves.flatMap(([del, add]) => {
    const no = refused.get(del) ?? refused.get(add);
    return no ? [del, add].map((op) => /** @type {[Op, Refusal]} */ ([op, { ...no, op }])) : [];
  });

/**
 * Does what it can of a list of operations. A move lands whole or not at all.
 *
 * @param {Deck} deck
 * @param {Op[]} ops
 * @param {Iterable<string>} unlock
 * @param {Entry[]} others what may not be written over
 */
function land(deck, ops, unlock, others) {
  const allowed = new Set(unlock);
  const moves = movesIn(deck, ops);
  /** @type {Map<Op, Refusal>} */
  let banned = new Map();
  for (;;) {
    const result = attempt(deck, ops, allowed, others, banned);
    const next = new Map([...brokenMoves(moves, result.refused), ...banned]);
    if (next.size === banned.size) return { ...result, refused: [...result.refused.values()] };
    banned = next;
  }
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
 * break. An operation that is no operation refuses the whole transaction,
 * whatever `onStale` says. Neither `deck` nor `tx` is changed.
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
  for (const { base = own.base } of own.ops) {
    if (!Number.isInteger(base) || base < own.base || base > deck.version) {
      throw new Error(`An operation cannot build on version ${base}`);
    }
  }
  /** @type {Refusal[]} */
  const wrong = own.ops.flatMap((op) => {
    const message = malformed(op);
    return message ? [{ op, why: 'invalid', message }] : [];
  });
  if (wrong.length > 0) return { deck, refused: wrong };
  const { landed, inverse, refused, ...next } = land(deck, own.ops, own.unlock ?? [], others);
  if (landed.length === 0 || (refused.length > 0 && own.onStale !== 'skip'))
    return { deck, refused };
  const version = deck.version + 1;
  return {
    deck: { ...next.deck, version },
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

/**
 * The locked blocks that taking back an entry may change: those that the entry
 * could change or has locked itself, if nobody has touched the lock since.
 *
 * @param {Deck} deck
 * @param {Entry} entry
 * @param {Op[]} ops what takes the entry back
 * @param {Entry[]} others
 */
function unlockedBy(deck, { tx }, ops, others) {
  const ids = ops.flatMap((op) =>
    op.t === 'del' || (op.t === 'set' && op.path === 'locked')
      ? changedBy(deck, op).map(({ id }) => id)
      : [],
  );
  return [...new Set([...(tx.unlock ?? []), ...ids])].filter((id) => {
    const lock = /** @type {Op} */ ({ t: 'set', id, path: 'locked' });
    return !others.some((other) => other.tx.ops.some((op) => collide(lock, new Set([id]), op)));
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
  if (!entry || version > deck.version) throw new Error(`The log has no version ${version}`);
  const others = standing(entriesAfter(deck, log, version));
  const after = rewind(deck, log, version);
  const before = rewind(after, [entry], version - 1);
  const ops = diff(after, before);
  const unlock = unlockedBy(deck, entry, ops, others);
  const { landed, refused } = land(deck, ops, unlock, others);
  return {
    tx: {
      id: crypto.randomUUID(),
      actor,
      base: deck.version,
      ops: landed,
      unlock,
      onStale: 'refuse',
      ...(refused.length === 0 && { undoes: version }),
    },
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
