import assert from 'node:assert/strict';
import { test } from 'node:test';
import { keyBetween, keysFor, rekey, unmoved } from '../../src/pptx/order.js';

test('keys sort as the list does, and there is always room', () => {
  const keys = keysFor(120);
  assert.deepEqual(keys.toSorted(), keys);
  let [low, high] = ['1', '2'];
  for (let i = 0; i < 200; i++) {
    const key = keyBetween(low, high);
    assert.ok(low < key && key < high, `${low} < ${key} < ${high}`);
    if (i % 3) high = key;
    else low = key;
  }
  for (const first of keys.slice(0, 20)) {
    const key = keyBetween('', first);
    assert.ok(key > '' && key < first);
  }
  assert.ok(keyBetween('9') > '9');
  assert.equal(keyBetween('a', 'a0'), 'a', 'nothing fits here');
  assert.equal(keyBetween('x', 'x00'), 'x0');
});

test('only what moved gets a new key', () => {
  const item = (/** @type {number} */ rank) => ({ key: `k${rank}`, rank });
  assert.deepEqual([...unmoved([3, 0, 1, 2])].sort(), [1, 2, 3]);
  const keys = rekey([item(3), item(0), undefined, item(1), item(2), undefined]);
  assert.deepEqual([keys[1], keys[3], keys[4]], ['k0', 'k1', 'k2']);
  assert.deepEqual(keys.toSorted(), keys);
  const nine = Array.from({ length: 9 }, (_, rank) => ({ key: `${rank + 1}`, rank }));
  assert.deepEqual(
    rekey([undefined, ...nine]).slice(1),
    nine.map(({ key }) => key),
  );
  const tied = [
    { key: 'a', rank: 0 },
    { key: 'a', rank: 1 },
  ];
  assert.deepEqual(rekey(tied), ['a', 'a']);
});
