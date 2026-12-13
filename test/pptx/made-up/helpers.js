import assert from 'node:assert/strict';
import { strFromU8, unzipSync } from 'fflate';
import { apply } from 'pptxkit';
import { exportPptx, importPptx, openPackage } from 'pptxkit/pptx';
import { talk } from './talk.js';

/** @typedef {import('../../../src/deck/index.js').Deck} Deck */
/** @typedef {import('../../../src/deck/index.js').Op} Op */

/** The parts of a file, read by a library other than ours. @param {Uint8Array} file */
export const partsOf = (file) =>
  Object.fromEntries(
    Object.entries(unzipSync(file)).map(([name, b]) => [
      name,
      strFromU8(b, !/\.(xml|rels)$/.test(name)),
    ]),
  );

/** @param {Uint8Array} a @param {Uint8Array} b the parts that are not the same in both */
export function changedParts(a, b) {
  const [x, y] = [partsOf(a), partsOf(b)];
  return [...new Set([...Object.keys(x), ...Object.keys(y)])].filter((name) => x[name] !== y[name]);
}

/** @param {string} text @param {RegExp} pattern */
const all = (text, pattern) => [...text.matchAll(pattern)].map((found) => found[1]);

/**
 * What makes PowerPoint repair a file, as far as it can be told without it.
 *
 * @param {Uint8Array} file
 */
export async function assertSound(file) {
  const pptx = await openPackage(file);
  for (const part of pptx.parts()) {
    assert.ok(pptx.contentType(part), `${part} has a content type`);
    const links = pptx.links(part);
    for (const link of links) assert.ok(link.external || link.part, `${part} ${link.id} leads on`);
    assert.equal(new Set(links.map(({ id }) => id)).size, links.length);
    if (!part.endsWith('.xml')) continue;
    const text = await pptx.text(part);
    for (const id of all(text, /\br:\w+="([^"]+)"/g))
      assert.ok(
        links.some((link) => link.id === id),
        `${part} uses ${id}`,
      );
    if (!part.startsWith('ppt/slides/')) continue;
    const ids = all(text, /<p:cNvPr id="(\d+)"/g);
    for (const id of all(text, /(?:spid|Cxn id)="(\d+)"/g))
      assert.ok(ids.includes(id), `${part} points at shape ${id}`);
  }
}

/**
 * Imports the made-up talk, changes it and exports it.
 *
 * @param {Op[] | ((deck: Deck) => Op[])} change
 * @param {{ file?: Uint8Array, assets?: Record<string, Uint8Array> }} [options]
 */
export async function trip(change, { file = talk(), assets = {} } = {}) {
  const { deck: before } = await importPptx(file);
  const ops = typeof change === 'function' ? change(before) : change;
  const { deck, refused } = apply(before, {
    id: 'change',
    actor: 'ann',
    base: 0,
    ops,
    onStale: 'refuse',
  });
  assert.deepEqual(refused, []);
  const out = await exportPptx(deck, assets, file);
  await assertSound(out.file);
  const { deck: again } = await importPptx(out.file);
  return { file, before, deck, out, again, parts: partsOf(out.file) };
}

/** A block without what only says where it comes from. @param {any} block */
export function lookOf(block) {
  const { src: _src, order: _order, ...look } = block;
  return look;
}

/** @param {string} id @param {string} path @param {any} value @returns {Op} */
export const set = (id, path, value) => ({ t: 'set', id, path, value });

/** @param {string} slide @param {string} id @param {any} node @param {'blocks' | 'builds'} [kind] @returns {Op} */
export const add = (slide, id, node, kind = 'blocks') => ({
  t: 'add',
  parent: slide,
  in: kind,
  id,
  node,
});
