import assert from 'node:assert/strict';
import { test } from 'node:test';
import { parseDeck } from 'pptxkit';
import { exportPptx, importPptx, openPackage, pull } from 'pptxkit/pptx';
import { add, assertSound, partsOf, set, trip } from './made-up/helpers.js';
import { talk, texts } from './made-up/talk.js';

const slide1 = 'ppt/slides/slide1.xml';
const slide3 = 'ppt/slides/slide3.xml';
const main = 'ppt/presentation.xml';
const words = (/** @type {string} */ text, more = {}) => [{ runs: [{ text, ...more }] }];
const whats = (/** @type {{ report: { what: string }[] }} */ { report }) =>
  report.map(({ what }) => what);

/** The slides in each section of the file. @param {Record<string, string>} parts */
const sections = (parts) =>
  [...(parts[main] ?? '').matchAll(/<p14:sldIdLst[^>]*>(.*?)<\/p14:sldIdLst>/g)].map(
    ([, list = '']) => [...list.matchAll(/ id="(\d+)"/g)].map(([, id]) => id),
  );

test('a slide stays in its section if only others moved or went', async () => {
  const moved = await trip([set('s256', 'order', '9'), { t: 'del', id: 's258' }]);
  assert.deepEqual(sections(moved.parts), [[], ['257', '256']]);
  const links = 'ppt/slides/_rels/slide3.xml.rels';
  const free = talk({
    [slide3]: texts[slide3].replace(/<a:hlinkClick[^>]*>/, ''),
    [links]: texts[links].replace(/<Relationship Id="rId2"[^>]*>/, ''),
  });
  const kept = await trip([set('s258', 'order', '15'), { t: 'del', id: 's257' }], { file: free });
  assert.deepEqual(sections(kept.parts), [['256'], ['258']]);
});

test('an entry that goes to another section takes its namespace along', async () => {
  const odd = texts[main].replace(
    '<p14:sldIdLst><p14:sldId id="256"/>',
    '<p14:sldIdLst xmlns:q="http://schemas.microsoft.com/office/powerpoint/2010/main"><q:sldId id="256"/>',
  );
  const { parts } = await trip([set('s256', 'order', '9')], { file: talk({ [main]: odd }) });
  assert.match(parts[main] ?? '', /<q:sldId xmlns:q="[^"]+" id="256"\/><\/p14:sldIdLst>/);
});

test('a block that went to a new slide stays, since that slide is not written', async () => {
  const { out, again } = await trip((deck) => {
    const block = deck.slides.s257?.blocks['s257-3'];
    const slide = { order: '9', layout: 'slideLayout1', blocks: { 's257-3': block }, builds: {} };
    return [
      { t: 'del', id: 's257-3' },
      { t: 'add', parent: deck.id, in: 'slides', id: 'new', node: slide },
    ];
  });
  assert.deepEqual(whats(out).sort(), ['moved block', 'slide']);
  assert.equal(Object.keys(again.slides.s257?.blocks ?? {}).length, 2);
});

test('a layout or a link is not mistaken for a slide of the same id', async () => {
  const { out, parts } = await trip((deck) => [
    { t: 'del', id: 's256' },
    { t: 'add', parent: deck.id, in: 'layouts', id: 's256', node: { name: 'New', slots: {} } },
    set('s257', 'layout', 's256'),
    { t: 'del', id: 'slideLayout2' },
    {
      t: 'add',
      parent: deck.id,
      in: 'slides',
      id: 'slideLayout2',
      node: { order: '9', layout: '', blocks: {}, builds: {} },
    },
    set('s258-2', 'content/paras', words('x', { link: '#slideLayout2' })),
  ]);
  assert.ok(whats(out).includes('layout') && whats(out).includes('the link #slideLayout2'));
  assert.match(parts['ppt/slides/_rels/slide2.xml.rels'] ?? '', /slideLayout1\.xml/);
});

test('a link that was taken out of the notes does not hold its slide', async () => {
  const noted = await trip([set('s256', 'notes', words('Go', { link: '#s258' }))]);
  const { again, out } = await trip([set('s256', 'notes', words('Go')), { t: 'del', id: 's258' }], {
    file: noted.out.file,
  });
  assert.deepEqual(out.report, []);
  assert.deepEqual(Object.keys(again.slides), ['s256', 's257']);
});

test('what is refused leaves nothing behind in the file', async () => {
  const { file, out } = await trip(
    [add('s256', 'n', { order: '9', content: { type: 'image', asset: 'a.png' } })],
    { assets: { 'a.png': new Uint8Array([1]) } },
  );
  assert.deepEqual(whats(out), ['image']);
  assert.deepEqual(out.file, file);
  const { out: named, again } = await trip((deck) => [
    set(deck.id, 'title', 'A\u0000B'),
    set('s256-2', 'name', 'A\u0000B'),
    set('s256-3', 'content/fill', '#ff0000+hue:21600000'),
    set('s256-7', 'content/fill', '#ff0000+alphaOff:100001'),
  ]);
  assert.deepEqual(whats(named).sort(), ['content/fill', 'content/fill', 'name', 'title']);
  assert.equal(again.title, 'A talk');
});

test('animations that nothing is left to play for go, in each version', async () => {
  const none = await trip([set('s256-3', 'content/paras', undefined)]);
  assert.deepEqual(whats(none.out), ['animation']);
  assert.equal(none.parts[slide1]?.match(/presetID/g)?.length, 2);

  const timing = /<p:timing>.*<\/p:timing>/.exec(texts[slide1])?.[0] ?? '';
  const last =
    /<p:cTn id="(\d+)" fill="hold"><p:stCondLst><p:cond delay="indefinite"\/><\/p:stCondLst>(?!.*delay="indefinite")/.exec(
      timing,
    )?.[1];
  const waits = timing.replace(
    '<p:cond delay="indefinite"/>',
    `<p:cond evt="onEnd" delay="0"><p:tn val="${last}"/></p:cond>`,
  );
  const other = timing.replaceAll('spid="4"', 'spid="2"');
  const both = `<mc:AlternateContent xmlns:mc="urn:mc"><mc:Choice Requires="p">${waits}</mc:Choice><mc:Fallback>${other}</mc:Fallback></mc:AlternateContent>`;
  const { parts } = await trip([{ t: 'del', id: 's256-4' }], {
    file: talk({ [slide1]: texts[slide1].replace(timing, both) }),
  });
  assert.ok(!parts[slide1]?.includes('<p:tn '));
});

test('a run keeps the namespaces of its look, and an empty run its look', async () => {
  const text = texts[slide3].replace(
    /<a:r>.*<\/a:r>/,
    '<a:r xmlns:q="urn:q"><a:rPr lang="en"><a:extLst><a:ext uri="x"><q:odd/></a:ext></a:extLst></a:rPr><a:t>Old</a:t></a:r>',
  );
  const { parts } = await trip([set('s258-2', 'content/paras', words('New'))], {
    file: talk({ [slide3]: text }),
  });
  assert.match(parts[slide3] ?? '', /<a:rPr xmlns:q="urn:q" lang="en">/);
  const { again } = await trip([
    set('s258-2', 'content/paras', words('', { bold: true, size: 48 })),
  ]);
  assert.deepEqual(
    again.slides.s258?.blocks['s258-2']?.content.paras,
    words('', { bold: true, size: 48 }),
  );
});

test('a SmartArt whose picture is missing is copied without one', async () => {
  const data = 'ppt/diagrams/data1.xml';
  const file = talk({ [data]: texts[data].replace('rId10', 'rId99') });
  const { parts, out } = await trip(
    (deck) => [add('s258', 'art', { ...deck.slides.s256?.blocks['s256-5'], order: '9' })],
    { file },
  );
  assert.deepEqual(out.report, []);
  assert.ok(!parts['ppt/diagrams/data2.xml']?.includes('relId'));
});

test('parts with odd names do not get in the way', async () => {
  const layout = 'ppt/slideLayouts/slideLayout2.xml';
  const links = 'ppt/slideMasters/_rels/slideMaster1.xml.rels';
  for (const name of ['s256', '__proto__']) {
    const rename = (/** @type {string} */ text) => text.replaceAll('slideLayout2', name);
    const { [layout]: old, 'ppt/slideLayouts/_rels/slideLayout2.xml.rels': rels, ...rest } = texts;
    const file = talk({
      '[Content_Types].xml': rename(rest['[Content_Types].xml']),
      [links]: rename(rest[links]),
      [rename(layout)]: old,
      [`ppt/slideLayouts/_rels/${name}.xml.rels`]: rels,
    });
    const { deck } = await importPptx(file);
    parseDeck(deck);
    assert.equal(Object.values(deck.layouts).filter((each) => each.name === 'Title low').length, 1);
  }
  const blocked = talk({ 'ppt/notesMasters': 'a part where a folder would be' });
  const { deck } = await importPptx(talk());
  const pptx = await openPackage(blocked);
  assert.equal(
    pptx.freeName('ppt/notesMasters/notesMaster.xml'),
    '_ppt/notesMasters/notesMaster1.xml',
  );
  assert.equal(deck.title, 'A talk');
});

test('a buffer that its owner uses again does not change what was read', async () => {
  const file = talk();
  const mine = new Uint8Array(file);
  const reading = importPptx(mine);
  mine.fill(0);
  const { deck } = await reading;
  await assertSound((await exportPptx(deck, {}, file)).file);
});

test('a marked chart that moved is not taken for one that took its place', async () => {
  const first = await trip([set('s257-3', 'box/x', 101)]);
  const parts = partsOf(first.out.file);
  const pptx = await openPackage(first.out.file);
  const from = 'ppt/slides/slide2.xml';
  const chart = /<p:graphicFrame>.*<\/p:graphicFrame>/.exec(parts[from] ?? '')?.[0] ?? '';
  const plain = chart.replace(/<a:extLst>.*?<\/a:extLst>/, '');
  pptx.write(from, (parts[from] ?? '').replace(chart, plain));
  const id = pptx.link(slide3, pptx.links(from)[1]?.type ?? '', { part: 'ppt/charts/chart1.xml' });
  const moved = chart.replace('r:id="rId3"', `r:id="${id}"`);
  pptx.write(slide3, (parts[slide3] ?? '').replace('</p:spTree>', `${moved}</p:spTree>`));
  const { tx, report } = await pull(first.out, await pptx.save());
  assert.deepEqual(
    tx.ops.map((op) => [op.t, op.id]),
    [
      ['del', 's257-3'],
      ['add', 's257-3'],
    ],
  );
  assert.deepEqual(whats({ report }), ['chart']);
});

test('a refused replacement keeps its animation when another shape changes', async () => {
  const { out, parts } = await trip([
    set('s256-3', 'content', { type: 'widget' }),
    set('s256-2', 'name', 'Other'),
  ]);
  assert.deepEqual(whats(out), ['widget']);
  assert.equal(parts[slide1]?.match(/presetID/g)?.length, 3);
});

test('a namespace that a file declares and does not use does not make it Strict', async () => {
  const strict = 'xmlns:s="http://purl.oclc.org/ooxml/presentationml/main"';
  const text = texts[main].replace('<p:presentation ', `<p:presentation ${strict} `);
  assert.equal((await importPptx(talk({ [main]: text }))).deck.title, 'A talk');
});
