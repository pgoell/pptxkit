import { hashOf, readPresentation } from './read.js';

export { openPackage } from '../package/index.js';
export { exportPptx } from './export/index.js';
export { pull } from './pull.js';

/**
 * @typedef {import('../deck/model.js').Deck} Deck
 * @typedef {import('./read.js').Assets} Assets
 * @typedef {import('./read.js').Loss} Loss
 */

/**
 * Turns a PowerPoint file into a deck. Keep the file as it is: the export needs it.
 *
 * @param {Uint8Array} file
 * @returns {Promise<{ deck: Deck, assets: Assets, report: Loss[] }>}
 */
export async function importPptx(file) {
  const original = new Uint8Array(file);
  const { deck, report, pictures, pptx } = await readPresentation(original);
  /** @type {Assets} */
  const assets = {};
  for (const [part, name] of pictures) assets[name] = await pptx.read(part);
  const origin = { file: 'origin.pptx', sha256: await hashOf(original) };
  return { deck: { ...deck, id: crypto.randomUUID(), origin }, assets, report };
}
