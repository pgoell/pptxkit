import assert from 'node:assert/strict';
import { test } from 'node:test';
import * as kit from 'pptxkit';
import { Session, sample, txOf } from './sample.js';

const box = { x: 1, y: 2, w: 3, h: 4 };
/** @type {(id: string, path: string, value?: any) => import('../../src/deck/index.js').Op} */
const set = (id, path, value) => ({ t: 'set', id, path, ...(value !== undefined && { value }) });
/** @type {(id: string, fields?: object) => import('../../src/deck/index.js').Op} */
const addBlock = (id, fields) => ({
  t: 'add',
  parent: 's1',
  in: 'blocks',
  id,
  node: { order: 'z', content: { type: 'text', paras: [] }, ...fields },
});
/** @type {(id: string) => import('../../src/deck/index.js').Op} */
const del = (id) => ({ t: 'del', id });
/** @param {Session} s */
const blocks = (s) => s.deck.slides.s1?.blocks ?? {};

test('two people change two properties of one block', () => {
  const s = new Session(kit);
  assert.deepEqual(s.apply(txOf('ann', 0, [set('b1', 'box', box)])), []);
  assert.deepEqual(s.apply(txOf('agent', 0, [set('b1', 'content/paras', ['New'])])), []);
  assert.deepEqual(blocks(s).b1, { order: 'a', box, content: { type: 'text', paras: ['New'] } });
  assert.equal(s.deck.version, 2);
});

test('a write over someone else’s is refused, and one over your own is not', () => {
  const s = new Session(kit);
  s.apply(txOf('ann', 0, [set('b1', 'box', box)]));
  assert.deepEqual(s.apply(txOf('agent', 0, [set('b1', 'box', { ...box, x: 9 })])), ['stale']);
  assert.deepEqual(s.apply(txOf('agent', 1, [set('b1', 'box', { ...box, x: 9 })])), []);
  assert.deepEqual(s.apply(txOf('agent', 1, [set('b1', 'box', { ...box, x: 8 })])), []);
  assert.deepEqual(s.apply(txOf(null, 2, [set('b1', 'box', { ...box, x: 7 })])), ['stale']);
  assert.equal(blocks(s).b1?.box?.x, 8);
});

test('a property and one inside it are the same thing, two that only begin alike are not', () => {
  const s = new Session(kit);
  s.apply(txOf('ann', 0, [set('b1', 'content', { type: 'image', asset: 'b.png' })]));
  assert.deepEqual(s.apply(txOf('agent', 0, [set('b1', 'content/paras', ['x'])])), ['stale']);
  s.apply(txOf('ann', 1, [set('b3', 'content/asset', 'c.png')]));
  assert.deepEqual(s.apply(txOf('agent', 1, [set('b3', 'content', { type: 'x' })])), ['stale']);
  assert.deepEqual(s.apply(txOf('agent', 1, [set('b3', 'content/assetNote', 'x')])), []);
});

test('a write that changes nothing is no change, even when it is late', () => {
  const s = new Session(kit);
  s.apply(txOf('ann', 0, [set('b1', 'box', box)]));
  assert.deepEqual(s.apply(txOf('agent', 0, [set('b1', 'box', { ...box })])), []);
  assert.equal(s.deck.version, 1);
});

test('skip lands the rest, refuse lands nothing', () => {
  const ops = [set('b1', 'box', { ...box, x: 5 }), set('b3', 'order', 'q')];
  for (const onStale of /** @type {const} */ (['skip', 'refuse'])) {
    const s = new Session(kit);
    s.apply(txOf('ann', 0, [set('b1', 'box', box)]));
    assert.deepEqual(s.apply(txOf('agent', 0, ops, { onStale })), ['stale']);
    assert.equal(blocks(s).b3?.order, onStale === 'skip' ? 'q' : 'c');
    assert.deepEqual(s.log.at(-1)?.tx.ops.length, 1);
  }
});

test('a locked block changes only if the transaction names it', () => {
  for (const op of [
    set('b2', 'order', 'x'),
    set('b2', 'locked'),
    set('b2', 'locked', false),
    del('b2'),
    del('s1'),
  ]) {
    const s = new Session(kit);
    assert.deepEqual(s.apply(txOf('agent', 0, [op])), ['locked']);
    assert.deepEqual(s.apply(txOf('agent', 0, [op], { unlock: ['b2'] })), []);
    assert.deepEqual(s.log[0]?.tx.unlock, ['b2']);
  }
  const s = new Session(kit);
  s.apply(txOf('agent', 0, [set('s1', 'locked', true)]));
  assert.deepEqual(s.apply(txOf('agent', 1, [set('s1', 'order', 'x')])), []);
});

test('a write to a deleted block is refused', () => {
  const s = new Session(kit);
  s.apply(txOf('ann', 0, [del('b1')]));
  assert.deepEqual(s.apply(txOf('agent', 0, [set('b1', 'box', box)])), ['gone']);
  assert.deepEqual(s.apply(txOf('agent', 0, [del('b1')])), ['gone']);
  s.apply(txOf('ann', 1, [del('s1')], { unlock: ['b2'] }));
  assert.deepEqual(s.apply(txOf('agent', 0, [set('b3', 'order', 'x')])), ['gone']);
  assert.deepEqual(s.apply(txOf('agent', 0, [addBlock('b9')])), ['gone']);
});

test('a delete does not take along what someone else has changed inside', () => {
  for (const op of [set('b1', 'box', box), addBlock('b9')]) {
    const s = new Session(kit);
    s.apply(txOf('ann', 0, [op]));
    assert.deepEqual(s.apply(txOf('agent', 0, [del('s1')], { unlock: ['b2'] })), ['stale']);
  }
});

test('a removed property is gone, and comes back with undo', () => {
  const s = new Session(kit);
  s.apply(txOf('ann', 0, [set('b1', 'box')]));
  assert.ok(!('box' in (blocks(s).b1 ?? {})));
  assert.deepEqual(s.undo(1, 'ann'), []);
  assert.deepEqual({ ...s.deck, version: 0 }, sample());
});

test('what would break the deck is refused', () => {
  /** @type {any[]} */
  const ops = [
    set('b1', 'box', { x: 1 }),
    set('b1', 'box', { ...box, w: Number.NaN }),
    set('b1', 'order'),
    set('b1', 'content/type'),
    set('b1', 'order/inside', 1),
    { t: 'set', id: 'b1', value: 1 },
    set('b1', '__proto__/polluted', 1),
    set('b1', 'content/__proto__/polluted', 1),
    set('s1', 'blocks', {}),
    set('s1', 'blocks/b1/order', 'x'),
    set('deck', 'version', 9),
    set('deck', 'schema', 9),
    set('deck', 'id', 'other'),
    set('deck', 'title', 1),
    del('deck'),
    addBlock('b1'),
    addBlock('s2'),
    addBlock('../evil'),
    addBlock('__proto__'),
    addBlock('b9', { content: 'text' }),
    { ...addBlock('b9'), in: 'slides' },
    { ...addBlock('b9'), parent: 'b1' },
    {
      t: 'add',
      parent: 'deck',
      in: 'slides',
      id: 's9',
      node: { order: 'a', layout: 'l1', blocks: { s9: {} }, builds: {} },
    },
    { t: 'move', id: 'b1' },
  ];
  for (const op of ops) {
    const s = new Session(kit);
    assert.deepEqual(
      s.apply(txOf('agent', 0, [op], { unlock: ['b2'] })),
      ['invalid'],
      JSON.stringify(op),
    );
    assert.deepEqual(s.deck, sample());
  }
  assert.equal(/** @type {any} */ ({}).polluted, undefined);
});

test('a log with a hole, or a version from the future, is an error and not a guess', () => {
  const s = new Session(kit);
  s.apply(txOf('ann', 0, [set('b1', 'order', 'x')]));
  const tx = txOf('agent', 0, [set('b1', 'order', 'y')]);
  assert.throws(() => kit.apply(s.deck, tx), /does not hold every change/);
  assert.throws(
    () => kit.apply(s.deck, { ...tx, base: 2 }, s.log),
    /nothing can build on version 2/,
  );
});

test('undo leaves later edits alone, and says which', () => {
  const s = new Session(kit);
  s.apply(txOf('agent', 0, [set('b1', 'box', box), set('b1', 'content/paras', ['Agent'])]));
  s.apply(txOf('ann', 1, [set('b1', 'content/paras', ['Ann'])]));
  assert.deepEqual(s.undo(1, 'ann'), ['stale']);
  assert.deepEqual(blocks(s).b1, {
    ...sample().slides.s1?.blocks.b1,
    content: { type: 'text', paras: ['Ann'] },
  });
});

test('undo and redo step back and forth through one person’s edits of one thing', () => {
  const s = new Session(kit);
  for (const order of ['1', '2', '3'])
    s.apply(txOf('ann', s.deck.version, [set('b1', 'order', order)]));
  const now = () => blocks(s).b1?.order;
  assert.deepEqual([s.undo(3, 'ann'), now()], [[], '2']);
  assert.deepEqual([s.undo(2, 'ann'), now()], [[], '1']);
  assert.deepEqual([s.undo(5, 'ann'), now()], [[], '2']);
  assert.deepEqual([s.undo(4, 'ann'), now()], [[], '3']);
  assert.deepEqual([s.undo(1, 'ann'), now()], [['stale'], '3']);
});

test('undo of a new block takes it away whole, or leaves it whole', () => {
  const ops = [addBlock('b9'), set('b9', 'content/paras', ['New'])];
  const s = new Session(kit);
  s.apply(txOf('agent', 0, ops));
  assert.deepEqual(s.undo(1, 'ann'), []);
  assert.deepEqual({ ...s.deck, version: 0 }, sample());

  const t = new Session(kit);
  t.apply(txOf('agent', 0, ops));
  t.apply(txOf('ann', 1, [set('b9', 'box', box)]));
  assert.deepEqual(t.undo(1, 'ann'), ['stale']);
  assert.deepEqual(blocks(t).b9?.content, { type: 'text', paras: ['New'] });
});

test('undo of a delete, a move and a lock', () => {
  const block = sample().slides.s1?.blocks.b1;
  /** @type {import('../../src/deck/index.js').Op[][]} */
  const all = [
    [del('s1')],
    [
      del('b1'),
      { t: 'add', parent: 's2', in: 'blocks', id: 'b1', node: /** @type {any} */ (block) },
    ],
    [set('b1', 'locked', true)],
    [set('b2', 'locked')],
    [addBlock('b9', { locked: true })],
    [addBlock('b9'), del('b9')],
  ];
  for (const ops of all) {
    const s = new Session(kit);
    assert.deepEqual(s.apply(txOf('agent', 0, ops, { unlock: ['b2'] })), []);
    assert.deepEqual(s.undo(1, 'ann'), [], JSON.stringify(ops));
    assert.deepEqual({ ...s.deck, version: 0 }, sample());
  }
});

test('undo does not go through a lock that came later', () => {
  const s = new Session(kit);
  s.apply(txOf('agent', 0, [set('b1', 'order', 'x')]));
  s.apply(txOf('ann', 1, [set('b1', 'locked', true)]));
  assert.deepEqual(s.undo(1, 'agent'), ['locked']);
});

test('a deck from outside is checked, and keeps what nobody knows', () => {
  const deck = /** @type {any} */ ({ ...sample(), later: { a: [1] } });
  assert.deepEqual(kit.parseDeck(structuredClone(deck)), deck);
  assert.throws(() => kit.parseDeck({ ...deck, schema: 2 }), /format 2.*Update pptxkit/);
  for (const broken of [
    null,
    [],
    {},
    { ...deck, id: undefined },
    { ...deck, version: -1 },
    { ...deck, slides: [] },
  ]) {
    assert.throws(() => kit.parseDeck(broken), /Not a deck/);
  }
  const twice = { ...deck, slides: { ...deck.slides, s3: { ...deck.slides.s1 } } };
  assert.throws(() => kit.parseDeck(twice), /used twice/);
});

test('a writer nobody knows counts as someone else, even after another such one', () => {
  const s = new Session(kit);
  s.apply(txOf(null, 0, [set('b1', 'order', 'x')]));
  assert.deepEqual(s.apply(txOf(null, 0, [set('b1', 'order', 'y')])), ['stale']);
});

test('diff takes a box, and a content of another type, as one change', () => {
  const edited = structuredClone(sample());
  const { b1, b3 } = /** @type {any} */ (edited.slides.s1).blocks;
  b1.box.x = 11;
  b3.content = { type: 'text', paras: [], unknown: 7 };
  assert.deepEqual(kit.diff(sample(), edited), [
    set('b1', 'box', { x: 11, y: 10, w: 100, h: 50 }),
    set('b3', 'content', { type: 'text', paras: [], unknown: 7 }),
  ]);
  assert.throws(() => kit.diff(sample(), { ...sample(), id: 'other' }), /two decks/);
});

test('diff then apply keeps names that are odd', () => {
  const base = sample();
  /** @type {any} */ (base.slides.s1).blocks.b1.style = {};
  const edited = structuredClone(base);
  const { b1 } = /** @type {any} */ (edited.slides.s1).blocks;
  b1[''] = 3;
  b1.style = { '': { 'a/b': 1 }, deep: JSON.parse('{"__proto__":{"x":1}}') };
  const { deck, refused } = kit.apply(base, txOf('ann', 0, kit.diff(base, edited)));
  assert.deepEqual(refused, []);
  assert.equal(JSON.stringify(deck.slides), JSON.stringify(edited.slides));
});

test('an operation of a wrong shape is refused, and the rest lands, whoever changed the block', () => {
  /** @type {any[]} */
  const wrong = [
    { t: 'set', id: 'b1', value: 1 },
    { t: 'set', id: 'b1', path: 7, value: 1 },
    { t: 'set', path: 'order', value: 'x' },
    { t: 'del' },
    { t: 'add', id: 'b9', node: {} },
    { t: 'add', parent: 's1', in: 'constructor', id: 'b9', node: {} },
    { t: 'add', parent: 's1', in: 'blocks', id: 'b9' },
    { t: 'constructor', id: 'b1' },
    { id: 'b1' },
    { t: { toString: null }, id: 'b1' },
  ];
  for (const op of wrong) {
    const s = new Session(kit);
    s.apply(txOf('ann', 0, [set('b1', 'box', box)]));
    const tx = txOf('agent', 0, [op, set('b3', 'order', 'q')], { onStale: 'skip' });
    assert.deepEqual([s.apply(tx), blocks(s).b3?.order], [['invalid'], 'q'], JSON.stringify(op));
  }
});

test('two spellings of one path are one property', () => {
  const s = new Session(kit);
  s.apply(txOf('ann', 0, [set('b1', 'meta/a~02b', 1)]));
  assert.deepEqual(s.apply(txOf('bob', 0, [set('b1', 'meta/a~2b', 2)])), ['stale']);
  assert.deepEqual(s.apply(txOf('bob', 0, [set('b1', 'meta/a~2', 2)])), []);
});
