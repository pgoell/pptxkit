/** Imports a made-up talk, changes it, exports it, and pulls an edit made in the exported file. */
export async function powerpoint({ apply }, { exportPptx, importPptx, openPackage, pull }, bytes) {
  const { deck, assets, report } = await importPptx(bytes);
  const ops = [
    { t: 'set', id: 's256-2', path: 'content/paras', value: [{ runs: [{ text: 'Final' }] }] },
    { t: 'set', id: 's256-5', path: 'box/x', value: 500 },
  ];
  const tx = { id: 'agent', actor: 'agent', base: deck.version, ops, onStale: 'refuse' };
  const next = apply(deck, tx).deck;
  const exported = await exportPptx(next, assets, bytes);

  const [before, after] = [await openPackage(bytes), await openPackage(exported.file)];
  const changed = [];
  for (const part of after.parts())
    if (String(await after.read(part)) !== String(await before.read(part))) changed.push(part);

  const slide = 'ppt/slides/slide1.xml';
  after.write(slide, (await after.text(slide)).replace('y="317500"', 'y="635000"'));
  const back = await pull(exported, await after.save());
  const pulled = back.tx.ops.map(({ id, path, value }) => `${id} ${path} y ${value.y}`);
  const foreign = report.filter(({ block }) => block).length;
  return `${foreign} foreign; changed ${changed}; pulled ${pulled}; ${back.matched.found} of ${back.matched.shapes} shapes`;
}
