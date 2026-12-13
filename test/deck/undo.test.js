import assert from 'node:assert/strict';
import { test } from 'node:test';
import * as kit from 'pptxkit';
import { Session, sample, txOf } from './sample.js';

/** @typedef {import('../../src/deck/index.js').Op} Op */

/** @type {(id: string, path: string, value?: any) => Op} */
const set = (id, path, value) => ({ t: 'set', id, path, ...(value !== undefined && { value }) });
/** @type {(parent: string, id: string, node?: object) => Op} */
const add = (parent, id, node) => ({
  t: 'add',
  parent,
  in: 'blocks',
  id,
  node: { order: 'z', content: { type: 'text', paras: [] }, ...node },
});
/** @type {(id: string) => Op} */
const del = (id) => ({ t: 'del', id });
/** @param {Session} s */
const blocks = (s) => /** @type {any} */ (s.deck.slides.s1?.blocks);
const title = set('deck', 'title', 'Agent');

test('undo takes back the rest when one thing was changed, deleted or locked since', () => {
  /** @type {[Op, string][]} */
  const cases = [
    [set('b1', 'order', 'ann'), 'stale'],
    [del('b1'), 'gone'],
    [set('b1', 'locked', true), 'locked'],
  ];
  for (const [later, why] of cases) {
    const s = new Session(kit);
    s.apply(txOf('agent', 0, [set('b1', 'order', 'agent'), title]));
    s.apply(txOf('ann', 1, [later]));
    assert.deepEqual([s.undo(1, 'ann'), s.deck.title], [[why], 'Made up']);
    assert.equal(s.log.at(-1)?.tx.undoes, undefined);
  }
});

test('undo of a new block that someone deleted says so', () => {
  const s = new Session(kit);
  s.apply(txOf('agent', 0, [add('s1', 'b9'), title]));
  s.apply(txOf('ann', 1, [del('b9')]));
  assert.deepEqual([s.undo(1, 'ann'), s.deck.title], [['gone'], 'Made up']);
});

test('undo of a move that was edited since leaves the block in its new place', () => {
  const s = new Session(kit);
  s.apply(txOf('agent', 0, [del('b1'), add('s2', 'b1', blocks(s).b1), title]));
  s.apply(txOf('ann', 1, [set('b1', 'order', 'ann')]));
  assert.deepEqual([s.undo(1, 'ann'), s.deck.title], [['stale', 'stale'], 'Made up']);
  assert.equal(s.deck.slides.s2?.blocks.b1?.order, 'ann');
  assert.ok(!('b1' in blocks(s)));
});

test('undo does not change a block through a lock that someone set again', () => {
  const s = new Session(kit);
  s.apply(txOf('ann', 0, [set('b2', 'order', 'x'), set('b2', 'locked')], { unlock: ['b2'] }));
  s.apply(txOf('bob', 1, [set('b2', 'locked', true)]));
  assert.deepEqual(s.undo(1, 'ann'), ['locked']);
  assert.deepEqual([blocks(s).b2.order, blocks(s).b2.locked], ['x', true]);

  const t = new Session(kit);
  t.apply(txOf('ann', 0, [set('b1', 'order', 'x'), set('b1', 'locked', true)]));
  t.apply(txOf('bob', 1, [set('b1', 'locked')], { unlock: ['b1'] }));
  t.apply(txOf('bob', 2, [set('b1', 'locked', true)]));
  t.undo(1, 'ann');
  assert.deepEqual([blocks(t).b1.order, blocks(t).b1.locked], ['x', true]);
});

test('undo brings back the deck from before, not a state in the middle of a transaction', () => {
  const s = new Session(kit);
  s.apply(
    txOf('ann', 0, [add('s1', 'b9'), set('b9', 'order', 'x'), set('b1', 'order', 'x'), del('s1')], {
      unlock: ['b2'],
    }),
  );
  assert.deepEqual(s.undo(1, 'ann'), []);
  assert.deepEqual({ ...s.deck, version: 0 }, sample());
});

test('undo of a new slide with a locked block in it', () => {
  const s = new Session(kit);
  const node = {
    order: 'z',
    layout: 'l1',
    builds: {},
    blocks: { b9: { order: 'a', locked: true, content: { type: 'text' } } },
  };
  s.apply(txOf('agent', 0, [{ t: 'add', parent: 'deck', in: 'slides', id: 's9', node }]));
  assert.deepEqual(s.undo(1, 'ann'), []);
  assert.deepEqual({ ...s.deck, version: 0 }, sample());
});

test('a move lands whole or not at all', () => {
  /** @type {[Op[], string[]][]} */
  const cases = [
    [[del('b1')], ['gone', 'gone']],
    [[set('b1', 'order', 'ann')], ['stale', 'stale']],
    [[del('s2')], ['gone', 'gone']],
  ];
  for (const [first, why] of cases) {
    const s = new Session(kit);
    const node = blocks(s).b1;
    s.apply(txOf('ann', 0, first));
    const before = s.deck;
    assert.deepEqual(
      s.apply(txOf('agent', 0, [del('b1'), add('s2', 'b1', node)], { onStale: 'skip' })),
      why,
    );
    assert.deepEqual(s.deck, before);
    assert.equal(
      s.apply(txOf('agent', 0, [add('s2', 'b1', node), del('b1')], { onStale: 'skip' })).length,
      2,
    );
    assert.deepEqual(s.deck, before);
  }
});

test('a delete does not land when the add that moves its node is malformed', () => {
  const inSlide = {
    in: 'slides',
    node: { order: 'z', layout: 'l1', builds: {}, blocks: { b1: {} } },
  };
  for (const wrong of [
    { parent: undefined },
    { in: 'constructor' },
    { ...inSlide, parent: undefined },
    { ...inSlide, id: 5 },
    inSlide,
    { node: undefined },
  ]) {
    const s = new Session(kit);
    const half = /** @type {Op} */ ({ ...add('s2', 'b1', blocks(s).b1), ...wrong });
    s.apply(txOf('agent', 0, [del('b1'), half], { onStale: 'skip' }));
    assert.deepEqual(s.deck, sample(), JSON.stringify(wrong));
  }
});

test('a block can be changed and locked in one transaction, in any order', () => {
  const s = new Session(kit);
  assert.deepEqual(
    s.apply(txOf('ann', 0, [set('b1', 'locked', true), set('b1', 'order', 'x')])),
    [],
  );
  assert.deepEqual([blocks(s).b1.locked, blocks(s).b1.order], [true, 'x']);
});

test('two people give one block its first style', () => {
  const s = new Session(kit);
  /** @param {object} style */
  const styled = (style) => {
    const edited = /** @type {any} */ (sample());
    edited.slides.s1.blocks.b1.style = style;
    return kit.diff(sample(), edited);
  };
  s.apply(txOf('ann', 0, styled({ font: 'Arial' })));
  assert.deepEqual(s.apply(txOf('bob', 0, styled({ color: 'red' }))), []);
  assert.deepEqual(blocks(s).b1.style, { font: 'Arial', color: 'red' });
});

test('an operation can say that its writer saw more than the rest', () => {
  const s = new Session(kit);
  s.apply(txOf('ann', 0, [set('b1', 'order', 'x'), set('b3', 'order', 'x')]));
  const ops = [{ ...set('b1', 'order', 'y'), base: 1 }, set('b3', 'order', 'y')];
  assert.deepEqual(s.apply(txOf('bob', 0, ops, { onStale: 'skip' })), ['stale']);
  assert.deepEqual([blocks(s).b1.order, blocks(s).b3.order], ['y', 'x']);
  for (const base of [-1, 3, 0.5]) {
    const tx = txOf('bob', 1, [{ ...set('b1', 'order', 'z'), base }]);
    assert.throws(() => s.apply(tx), /cannot build on version/);
  }
});

test('names that a deck folder needs in its files are not free', () => {
  const s = new Session(kit);
  for (const op of [set('s1', 'version', 7), set('s1', 'unlock', []), set('deck', 'unlock', [])]) {
    assert.deepEqual(s.apply(txOf('ann', 0, [op])), ['invalid']);
  }
});
