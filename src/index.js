import manifest from '../package.json' with { type: 'json' };

/** The version of this package. */
export const version = manifest.version;

export { apply, diff, parseDeck, replay, rewind, undo } from './deck/index.js';
