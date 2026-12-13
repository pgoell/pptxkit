import { openDeck } from 'pptxkit/node';

/** Changes two slides, deletes one and adds one, in one transaction. */
const host = await openDeck(/** @type {string} */ (process.argv[2]));
await host.apply({
  id: 'both',
  actor: 'ann',
  base: 1,
  onStale: 'refuse',
  ops: [
    { t: 'set', id: 'b1', path: 'order', value: 'new' },
    { t: 'set', id: 's2', path: 'notes', value: ['new'] },
    { t: 'del', id: 's3' },
    {
      t: 'add',
      parent: 'deck',
      in: 'slides',
      id: 's4',
      node: { order: 'd', layout: 'l1', blocks: {}, builds: {} },
    },
  ],
});
