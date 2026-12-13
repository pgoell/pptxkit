/**
 * Opens a deck, changes one slide and saves it, then opens the result and says
 * what differs. Runs as it is in Node and in a page.
 *
 * @param {typeof import('pptxkit/pptx')} pptxkit
 * @param {Uint8Array} file
 */
export async function roundTrip({ openPackage }, file) {
  const before = await openPackage(file);
  const slide = 'ppt/slides/slide1.xml';
  const pptx = await openPackage(file);
  pptx.write(slide, (await pptx.text(slide)).replace('</a:t>', ' changed</a:t>'));
  const after = await openPackage(await pptx.save());

  const changed = [];
  for (const name of before.parts()) {
    const [a, b] = [await before.read(name), await after.read(name)];
    if (a.length !== b.length || a.some((byte, i) => byte !== b[i])) changed.push(name);
  }
  const same = String(before.parts()) === String(after.parts());
  return `changed ${changed} of ${before.parts().length} parts${same ? '' : ', and the list of parts'}`;
}
