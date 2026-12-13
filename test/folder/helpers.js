import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { after } from 'node:test';
import { createDeck } from 'pptxkit/node';
import { sample, txOf } from '../deck/sample.js';

export const root = mkdtempSync(join(tmpdir(), 'pptxkit-'));
after(() => rmSync(root, { recursive: true }));

let count = 0;
export async function newFolder() {
  const dir = join(root, String(++count));
  const deck = sample();
  deck.slides.s3 = { order: 'c', layout: 'l1', blocks: {}, builds: {} };
  return { dir, host: await createDeck(dir, deck) };
}

/** @param {string} dir @param {string} file @returns {any} */
export const json = (dir, file) => JSON.parse(readFileSync(join(dir, file), 'utf8'));

/** @param {string} dir @param {string} file @param {(value: any) => void} change */
export function edit(dir, file, change) {
  const value = json(dir, file);
  change(value);
  writeFileSync(join(dir, file), JSON.stringify(value, null, 2));
}

/** @param {string} dir */
export const bytes = (dir) =>
  Object.fromEntries(
    ['deck.json', ...readdirSync(join(dir, 'slides')).map((name) => `slides/${name}`)].map(
      (file) => [file, readFileSync(join(dir, file), 'utf8')],
    ),
  );

/** The files say exactly what the deck says. @param {string} dir @param {any} deck */
export function assertFilesMatch(dir, deck) {
  const { slides, version, ...main } = deck;
  const { version: label, ...value } = json(dir, 'deck.json');
  assert.deepEqual([Number.parseInt(label, 10), value], [version, main]);
  assert.deepEqual(
    readdirSync(join(dir, 'slides')).sort(),
    Object.keys(slides)
      .map((id) => `${id}.json`)
      .sort(),
  );
  for (const [id, slide] of Object.entries(slides)) {
    const { version: _, ...value } = json(dir, `slides/${id}.json`);
    assert.deepEqual(value, slide);
  }
}

export const box = { x: 1, y: 2, w: 3, h: 4 };
export const move = (/** @type {number} */ base) =>
  txOf('ann', base, [{ t: 'set', id: 'b1', path: 'box', value: box }]);

/**
 * Runs `change.js` on a folder, with another script loaded before it.
 *
 * @param {string} before
 * @param {string} dir
 * @param {Record<string, string>} env
 */
export const changeIn = (before, dir, env) =>
  spawnSync(
    process.execPath,
    ['--import', join(import.meta.dirname, before), join(import.meta.dirname, 'change.js'), dir],
    { env: { ...process.env, ...env }, encoding: 'utf8' },
  );
