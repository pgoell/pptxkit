import assert from 'node:assert/strict';
import { test } from 'node:test';
import * as kit from 'pptxkit';
import { Session, sample, txOf } from './sample.js';

/** @param {number} seed */
function dice(seed) {
  let state = seed;
  return (/** @type {number} */ sides) => {
    state = (Math.imul(state, 1664525) + 1013904223) >>> 0;
    return Math.floor((state / 2 ** 32) * sides);
  };
}

/** @typedef {ReturnType<typeof dice>} Dice */

/**
 * @template T
 * @param {Dice} roll
 * @param {T[]} list
 */
const pick = (roll, list) => /** @type {T} */ (list[roll(list.length)]);

/**
 * @param {Dice} roll
 * @returns {any}
 */
const value = (roll) => {
  /** @type {any[]} */
  const some = [
    roll(5),
    'text',
    null,
    [],
    [1, { a: null }],
    {},
    { type: 'x', 'a/b~': roll(3) },
    { constructor: 1 },
  ];
  return pick(roll, some);
};

/** @param {Dice} roll */
const block = (roll) => ({
  order: String(roll(9)),
  content: { type: pick(roll, ['text', 'image']), paras: [value(roll)] },
  ...(roll(2) && { box: { x: roll(99), y: roll(99), w: roll(99), h: roll(99) } }),
  ...(roll(6) === 0 && { locked: true }),
});

const ids = ['deck', 'm1', 'l1', 's1', 's2', 's3', 'b1', 'b2', 'b3', 'b4', 'b5', 'e1'];
const paths = [
  'box',
  'order',
  'content',
  'content/type',
  'content/paras',
  'content/x/y',
  'content/x',
  'locked',
  'odd',
  'odd/a~1b~0',
  'theme/colors/accent1',
  'title',
  'notes',
];

/**
 * @param {Dice} roll
 * @returns {import('../../src/deck/index.js').Op}
 */
function randomOp(roll) {
  const id = pick(roll, ids);
  const kind = roll(10);
  if (kind === 0) return { t: 'del', id };
  if (kind === 1)
    return {
      t: 'add',
      parent: pick(roll, ['s1', 's2', 's3']),
      in: 'blocks',
      id,
      node: block(roll),
    };
  if (kind === 2) {
    const node = {
      order: 'n',
      layout: 'l1',
      blocks: { [pick(roll, ids)]: block(roll) },
      builds: {},
    };
    return { t: 'add', parent: 'deck', in: 'slides', id, node };
  }
  const path = pick(roll, paths);
  const known =
    path === 'box' ? block(roll).box : path === 'content' ? block(roll).content : value(roll);
  return { t: 'set', id, path, ...(roll(5) && known !== undefined && { value: known }) };
}

/** @param {number} seed */
function randomSession(seed) {
  const roll = dice(seed);
  const s = new Session(kit);
  for (let i = 0; i < 25; i++) {
    if (roll(5) === 0 && s.log.length > 0) {
      s.undo(1 + roll(s.log.length), pick(roll, ['ann', 'bob']));
      continue;
    }
    s.apply(
      txOf(
        pick(roll, ['ann', 'bob', null]),
        Math.max(0, s.deck.version - roll(4)),
        Array.from({ length: 1 + roll(4) }, () => randomOp(roll)),
        {
          onStale: pick(roll, ['skip', 'skip', 'refuse']),
          unlock: roll(2) ? ['b1', 'b2', 'b3', 'b4', 'b5'] : [],
        },
      ),
    );
  }
  return s;
}

const sessions = Array.from({ length: 400 }, (_, seed) => randomSession(seed + 1));

test('the random sessions do a lot of everything', () => {
  const landed = sessions.flatMap(({ log }) => log);
  const ops = landed.flatMap(({ tx }) => tx.ops);
  assert.ok(landed.length > 2000, `${landed.length} transactions`);
  for (const t of ['set', 'add', 'del']) assert.ok(ops.filter((op) => op.t === t).length > 200, t);
  assert.ok(landed.filter(({ tx }) => tx.undoes).length > 200);
});

test('every deck on the way is a valid deck', () => {
  for (const { deck } of sessions) kit.parseDeck(deck);
});

test('the log, as text, replays to the same deck', () => {
  for (const { deck, log } of sessions) {
    assert.deepEqual(kit.replay(sample(), JSON.parse(JSON.stringify(log))), deck);
  }
});

test('the log runs back to every earlier version', () => {
  for (const { deck, log } of sessions) {
    for (const version of [0, Math.floor(deck.version / 2)]) {
      const there = kit.replay(sample(), log.slice(0, version));
      assert.deepEqual(kit.rewind(deck, log, version), there);
    }
  }
});

test('diff and then apply gives the edited deck', () => {
  for (const [i, { deck }] of sessions.entries()) {
    const from = {
      .../** @type {Session} */ (sessions[(i + 1) % sessions.length]).deck,
      version: 0,
    };
    const tx = txOf('ann', 0, kit.diff(from, deck), { unlock: ids });
    const { deck: got, refused } = kit.apply(from, tx);
    assert.deepEqual(refused, []);
    assert.deepEqual({ ...got, version: 0 }, { ...deck, version: 0 });
    assert.deepEqual(kit.diff(got, deck), []);
  }
});

test('undo right away gives the deck from before', () => {
  for (const { deck, log } of sessions) {
    if (log.length === 0) continue;
    const s = new Session(kit);
    s.deck = deck;
    s.log = [...log];
    if (s.undo(deck.version, 'ann').length > 0) continue;
    const before = kit.rewind(deck, log, deck.version - 1);
    assert.deepEqual({ ...s.deck, version: 0 }, { ...before, version: 0 });
  }
});

test('an odd value in any field of any operation is refused, never an error', () => {
  /** @type {any[]} */
  const odd = [
    undefined,
    null,
    0,
    -1.5,
    true,
    '',
    '__proto__',
    'constructor',
    [],
    {},
    { toString: null },
    { a: { toString: null } },
  ];
  const node = { order: 'z', content: { type: 'text' } };
  /** @type {any[]} */
  const whole = [
    { t: 'set', id: 'b1', path: 'content/paras', value: [] },
    { t: 'del', id: 'b1' },
    { t: 'add', parent: 's2', in: 'blocks', id: 'b1', node },
    {
      t: 'add',
      parent: 'deck',
      in: 'slides',
      id: 's9',
      node: { order: 'z', layout: 'l1', blocks: { b1: node }, builds: {} },
    },
  ];
  const last = { t: 'set', id: 'deck', path: 'title', value: 'Landed' };
  let count = 0;
  for (const op of whole) {
    for (const field of Object.keys(op)) {
      for (const value of odd) {
        for (const other of whole) {
          const s = new Session(kit);
          s.apply(
            txOf('ann', 0, [
              { t: 'set', id: 'b1', path: 'content', value: { type: 'text', paras: ['Ann'] } },
            ]),
          );
          s.apply(
            txOf('bob', 0, [{ ...op, [field]: value }, other, /** @type {any} */ (last)], {
              onStale: 'skip',
            }),
          );
          assert.equal(s.deck.title, 'Landed', JSON.stringify([op.t, field, value, other.t]));
          const text = JSON.stringify(s.deck.slides);
          assert.ok(
            text.includes('"b1":') && text.includes('"Ann"'),
            JSON.stringify([op.t, field, value, other.t]),
          );
          kit.parseDeck(s.deck);
          count++;
        }
      }
    }
  }
  assert.ok(count > 500);
});
