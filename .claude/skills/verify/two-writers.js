/**
 * A person moves a block while an agent rewrites its text from an older copy of
 * the deck. Then the agent's change is undone. Runs as it is in Node and in a page.
 *
 * @param {typeof import('pptxkit')} pptxkit
 * @param {import('pptxkit').Deck} deck
 */
export function twoWriters({ apply, diff, parseDeck, undo }, deck) {
  const start = parseDeck(deck);
  const box = { x: 500, y: 10, w: 100, h: 50 };
  /** @type {import('pptxkit').Tx} */
  const drag = { id: 'drag', actor: 'person', base: 0, onStale: 'refuse', ops: [{ t: 'set', id: 'b1', path: 'box', value: box }] };
  const moved = apply(start, drag);

  const edited = structuredClone(start);
  edited.slides.s1.blocks.b1.content.paras = ['Agent'];
  edited.slides.s1.blocks.b1.box.x = 0;
  const both = apply(moved.deck, { id: 'edit', actor: 'agent', base: 0, onStale: 'skip', ops: diff(start, edited) }, [moved.entry]);
  const { tx } = undo(both.deck, [moved.entry, both.entry], 2, 'person');
  const undone = apply(both.deck, tx);

  const say = (state) => `${state.slides.s1.blocks.b1.content.paras} at ${state.slides.s1.blocks.b1.box.x}`;
  return `${say(both.deck)}, refused ${both.refused.map(({ op }) => op.path)}; after undo ${say(undone.deck)}`;
}
