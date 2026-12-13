/** @typedef {import('../../src/deck/index.js').Deck} Deck */

/** @returns {Deck} a made-up deck: s1 has three blocks, b2 is locked, and a build of b1 */
export const sample = () => ({
  schema: 1,
  id: 'deck',
  version: 0,
  title: 'Made up',
  size: { w: 1920, h: 1080 },
  theme: { colors: { accent1: '#0a0', accent2: '#00a' }, 'odd/key~': 1 },
  masters: { m1: { name: 'Master' } },
  layouts: { l1: { name: 'Title and content', master: 'm1' } },
  slides: {
    s1: {
      order: 'a',
      layout: 'l1',
      notes: [],
      fromTheFuture: { kept: [1, null, { deep: true }] },
      blocks: {
        b1: {
          order: 'a',
          box: { x: 10, y: 10, w: 100, h: 50 },
          content: { type: 'text', paras: ['Title'] },
        },
        b2: { order: 'b', locked: true, content: { type: 'text', paras: ['Locked'] } },
        b3: { order: 'c', content: { type: 'image', asset: 'a.png', unknown: 7 } },
      },
      builds: { e1: { block: 'b1', effect: 'fade' } },
    },
    s2: { order: 'b', layout: 'l1', blocks: {}, builds: {} },
  },
});

let count = 0;

/**
 * @param {string | null} actor
 * @param {number} base
 * @param {import('../../src/deck/index.js').Op[]} ops
 * @param {Partial<import('../../src/deck/index.js').Tx>} [more]
 * @returns {import('../../src/deck/index.js').Tx}
 */
export const txOf = (actor, base, ops, more) => ({
  id: `t${++count}`,
  actor,
  base,
  ops,
  onStale: 'refuse',
  ...more,
});

/**
 * @template T
 * @param {T} value
 * @returns {T}
 */
export function frozen(value) {
  if (typeof value === 'object' && value !== null && !Object.isFrozen(value)) {
    Object.freeze(value);
    Object.values(value).forEach(frozen);
  }
  return value;
}

/** A deck with its log, as a host keeps it. Everything in it is frozen. */
export class Session {
  deck = frozen(sample());
  /** @type {import('../../src/deck/index.js').Entry[]} */
  log = [];
  /** @param {typeof import('pptxkit')} kit */
  constructor(kit) {
    this.kit = kit;
  }

  /** @param {import('../../src/deck/index.js').Tx} tx */
  apply(tx) {
    const { deck, entry, refused } = this.kit.apply(this.deck, frozen(tx), this.log);
    this.deck = frozen(deck);
    if (entry) this.log.push(frozen(entry));
    return refused.map(({ why }) => why);
  }

  /**
   * @param {number} version
   * @param {string} actor
   */
  undo(version, actor) {
    const { tx, refused } = this.kit.undo(this.deck, this.log, version, actor);
    return [...refused.map(({ why }) => why), ...this.apply(tx)];
  }
}
