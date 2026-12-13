import assert from 'node:assert/strict';
import { test } from 'node:test';
import { exportPptx, importPptx } from 'pptxkit/pptx';
import { add, changedParts, lookOf, partsOf, set, trip } from './made-up/helpers.js';
import { talk, texts } from './made-up/talk.js';

const slide1 = 'ppt/slides/slide1.xml';
const before = texts[slide1];
/** @param {string} text @param {string} start @param {string} end */
const between = (text, start, end) => text.slice(text.indexOf(start), text.lastIndexOf(end));

test('a deck that nobody changed gives the same bytes', async () => {
  const { file, out } = await trip([]);
  assert.deepEqual(out.file, file);
  assert.deepEqual(out.report, []);
});

test('a new title and a moved SmartArt change two shapes of one part', async () => {
  const { file, out, again, parts } = await trip([
    set('s256-2', 'content/paras', [{ runs: [{ text: 'Final & <done>' }] }]),
    set('s256-5', 'box', { x: 300, y: 700, w: 500, h: 250 }),
  ]);
  assert.deepEqual(changedParts(file, out.file), [slide1]);
  assert.deepEqual(out.report, []);
  const after = parts[slide1] ?? '';
  const pointsToProcess = between(before, '<p:sp><p:nvSpPr><p:cNvPr id="3"', '<p:graphicFrame>');
  assert.ok(after.includes(pointsToProcess), 'the shapes between the two keep their bytes');
  assert.equal(
    after.slice(after.indexOf('</p:graphicFrame>')),
    before.slice(before.indexOf('</p:graphicFrame>')),
  );
  assert.equal(after.slice(0, after.indexOf('<p:sp>')), before.slice(0, before.indexOf('<p:sp>')));
  const blocks = again.slides.s256?.blocks ?? {};
  assert.equal(blocks['s256-2']?.content.paras[0].runs[0].text, 'Final & <done>');
  assert.equal(blocks['s256-2']?.box, undefined, 'the title still takes its place from the layout');
  assert.deepEqual(blocks['s256-5']?.box, { x: 300, y: 700, w: 500, h: 250 });
  assert.equal(
    (after.match(/creationId /g) ?? []).length,
    4,
    'both shapes got an id, and no other',
  );
});

test('a changed text keeps what a deck does not know of it', async () => {
  const { parts, again } = await trip((deck) => {
    const paras = structuredClone(deck.slides.s256?.blocks['s256-3']?.content.paras);
    paras[0].runs[0] = {
      ...paras[0].runs[0],
      text: 'First ',
      bold: undefined,
      color: 'accent2',
      italic: true,
    };
    paras[0].runs[1].link = 'mailto:nobody@example.com';
    paras.splice(1, 0, { runs: [{ text: 'New' }], level: 2, align: 'right' });
    return [set('s256-3', 'content/paras', JSON.parse(JSON.stringify(paras)))];
  });
  const text = parts[slide1] ?? '';
  assert.match(
    text,
    /<a:buChar char="•"\/><\/a:pPr><a:r><a:rPr lang="en-GB" sz="2400" spc="30" i="1"><a:solidFill><a:schemeClr val="accent2"><\/a:schemeClr><\/a:solidFill><a:latin/,
  );
  assert.ok(text.includes('<a:normAutofit fontScale="90000"/>'));
  assert.ok(
    text.includes('<a:r><a:rPr/><a:t>Two</a:t></a:r>'),
    'the last paragraph keeps its bytes',
  );
  assert.ok(
    !parts['ppt/slides/_rels/slide1.xml.rels']?.includes('example.com/?a=1'),
    'the old link is gone',
  );
  const paras = again.slides.s256?.blocks['s256-3']?.content.paras;
  assert.deepEqual(paras[1], { runs: [{ text: 'New' }], level: 2, align: 'right' });
  assert.equal(paras[0].runs[1].link, 'mailto:nobody@example.com');
});

test('a placeholder can leave its layout and come back', async () => {
  const box = { x: 1.5, y: 2, w: 3, h: 4, rot: -30 };
  const { out, again } = await trip([set('s256-2', 'box', box)]);
  assert.deepEqual(again.slides.s256?.blocks['s256-2']?.box, box);
  const back = await trip([set('s256-2', 'box', undefined)], { file: out.file });
  assert.equal(back.again.slides.s256?.blocks['s256-2']?.box, undefined);
  assert.deepEqual(back.out.report, []);
});

test('both versions of a shape move together', async () => {
  const { parts } = await trip([set('s256-6', 'box', { x: 0, y: 1, w: 2, h: 3 })]);
  assert.equal(
    parts[slide1]?.match(/<a:off x="0" y="6350"\/><a:ext cx="12700" cy="19050"\/>/g)?.length,
    2,
  );
});

test('a deleted shape takes its animation and its links along, and no other', async () => {
  const { parts, again } = await trip([
    { t: 'del', id: 's256-4' },
    { t: 'del', id: 's256-5' },
  ]);
  const text = parts[slide1] ?? '';
  assert.equal(text.match(/presetID/g)?.length, 2, 'the two points still play');
  assert.ok(!text.includes('endCxn') && text.includes('stCxn'));
  assert.deepEqual(
    Object.keys(parts).filter((name) => /media|diagrams/.test(name)),
    [],
  );
  assert.equal(Object.keys(again.slides.s256?.blocks ?? {}).length, 4);
  const none = await trip([
    { t: 'del', id: 's256-4' },
    { t: 'del', id: 's256-3' },
  ]);
  assert.ok(!none.parts[slide1]?.includes('p:timing'));
});

test('the animation of a paragraph that is gone is taken out and reported', async () => {
  const { out, parts } = await trip([
    set('s256-3', 'content/paras', [{ runs: [{ text: 'One' }] }]),
  ]);
  assert.equal(parts[slide1]?.match(/presetID/g)?.length, 2);
  assert.deepEqual(
    out.report.map(({ what, block }) => [what, block]),
    [['animation', 's256-3']],
  );
});

test('a copied SmartArt and a copied chart get parts of their own, also on another slide', async () => {
  const { parts, again, out } = await trip((deck) => {
    const art = /** @type {any} */ (deck.slides.s256?.blocks['s256-5']);
    const chart = /** @type {any} */ (deck.slides.s257?.blocks['s257-3']);
    return [
      add('s256', 'same', { ...art, order: '9', box: { x: 1, y: 2, w: 3, h: 4 } }),
      add('s258', 'art', { ...art, order: '8' }),
      add('s258', 'chart', { ...chart, order: '9' }),
    ];
  });
  assert.deepEqual(out.report, []);
  assert.deepEqual(
    Object.keys(parts)
      .filter((name) => /(data|drawing|chart|book)\d\.xm?ls?x?$/.test(name))
      .sort(),
    [1, 2, 3]
      .flatMap((n) => [`ppt/diagrams/data${n}.xml`, `ppt/diagrams/drawing${n}.xml`])
      .concat([
        'ppt/charts/chart1.xml',
        'ppt/charts/chart2.xml',
        'ppt/embeddings/book1.xlsx',
        'ppt/embeddings/book2.xlsx',
      ])
      .sort(),
  );
  for (const [slide, data] of [
    ['slide1', 'data2'],
    ['slide3', 'data3'],
  ]) {
    const id = /relId="(\w+)"/.exec(parts[`ppt/diagrams/${data}.xml`] ?? '')?.[1];
    const link = new RegExp(`Id="${id}"[^>]*drawing${data?.at(-1)}\\.xml`);
    assert.match(parts[`ppt/slides/_rels/${slide}.xml.rels`] ?? '', link);
  }
  assert.deepEqual(
    Object.values(again.slides.s258?.blocks ?? {}).map(({ content }) => content.label),
    [undefined, 'SmartArt', 'chart'],
  );
});

test('a connector on another slide lets go of what it was glued to', async () => {
  const { parts, again, deck } = await trip((old) => {
    const arrow = old.slides.s256?.blocks['s256-7'];
    return [{ t: 'del', id: 's256-7' }, add('s258', 's256-7', { ...arrow, order: '9' })];
  });
  assert.ok(!parts['ppt/slides/slide3.xml']?.includes('Cxn id='));
  const moved = Object.values(again.slides.s258?.blocks ?? {})[1];
  assert.deepEqual(lookOf(moved), lookOf(deck.slides.s258?.blocks['s256-7']));
});

test('new texts, shapes and pictures are written, and read back the same', async () => {
  const bytes = new Uint8Array([1, 2, 3]);
  const nodes = {
    words: {
      order: '00',
      name: 'Words',
      alt: 'a "quote"',
      box: { x: 1, y: 2, w: 3, h: 4 },
      content: {
        type: 'text',
        paras: [
          {
            runs: [
              { text: 'Hi\tthere\nyou ' },
              { text: '!', underline: true, size: 20, font: 'Arial', link: '#s256' },
            ],
          },
          { runs: [] },
        ],
      },
    },
    circle: {
      order: '25',
      name: 'Circle',
      box: { x: 5, y: 6, w: 7, h: 8 },
      content: {
        type: 'shape',
        geom: 'ellipse',
        fill: '#ff0000+alpha:50000',
        paras: [{ runs: [] }],
      },
    },
    logo: {
      order: '99',
      name: 'Logo',
      box: { x: 5, y: 6, w: 7, h: 8 },
      content: { type: 'image', asset: 'logo.png' },
    },
    twice: {
      order: '98',
      name: 'Logo',
      box: { x: 5, y: 6, w: 7, h: 8 },
      content: { type: 'image', asset: 'logo.png' },
    },
  };
  const { out, parts, again } = await trip(
    Object.entries(nodes).map(([id, node]) => add('s256', id, node)),
    { assets: { 'logo.png': bytes } },
  );
  assert.deepEqual(out.report, []);
  const found = Object.values(again.slides.s256?.blocks ?? {});
  assert.deepEqual(
    found.map(({ name }) => name),
    ['Words', 'Title 1', 'Points', 'Circle', 'Logo', 'Process', 'Formula', 'Arrow', 'Logo', 'Logo'],
  );
  assert.deepEqual(lookOf(found[0]), lookOf(nodes.words));
  assert.deepEqual(lookOf(found[3]), lookOf(nodes.circle));
  assert.equal(
    Object.keys(parts).filter((name) => name.includes('media')).length,
    2,
    'two blocks share one picture',
  );
  assert.equal(out.map.circle?.part, slide1);
});

test('a picture is swapped, and the old one goes', async () => {
  const { parts, out } = await trip([set('s256-4', 'content/asset', 'new.jpg')], {
    assets: { 'new.jpg': new Uint8Array([9]) },
  });
  assert.deepEqual(
    Object.keys(parts).filter((name) => name.includes('media')),
    ['ppt/media/image1.jpg'],
  );
  assert.deepEqual(out.report, []);
});

test('shapes change places, and each keeps its bytes', async () => {
  const { parts, again } = await trip([set('s256-2', 'order', '9')]);
  const names = Object.values(again.slides.s256?.blocks ?? {}).map(({ name }) => name);
  assert.deepEqual(names, ['Points', 'Logo', 'Process', 'Formula', 'Arrow', 'Title 1']);
  const title = between(before, '<p:sp>', '<p:sp><p:nvSpPr><p:cNvPr id="3"');
  assert.ok(parts[slide1]?.includes(title));
});

test('slides are ordered, hidden and deleted, and sections follow', async () => {
  const { parts, again, out } = await trip([
    set('s256', 'order', '9'),
    set('s256', 'hidden', true),
    set('s257', 'hidden', undefined),
    { t: 'del', id: 's258' },
  ]);
  assert.deepEqual(Object.keys(again.slides), ['s257', 's256']);
  assert.deepEqual(
    Object.values(again.slides).map(({ hidden }) => hidden),
    [undefined, true],
  );
  assert.ok(!('ppt/slides/slide3.xml' in parts));
  assert.deepEqual(out.report, []);
  const sections = [
    ...(parts['ppt/presentation.xml'] ?? '').matchAll(/<p14:sldIdLst>(.*?)<\/p14:sldIdLst>/g),
  ].map((found) => found[1]);
  assert.deepEqual(sections, ['', '<p14:sldId id="257"/><p14:sldId id="256"/>']);
});

test('a slide that another one links to is not deleted, and the report says so', async () => {
  const { again, out } = await trip([{ t: 'del', id: 's257' }]);
  assert.deepEqual(Object.keys(again.slides), ['s256', 's257', 's258']);
  assert.deepEqual(
    out.report.map(({ what, slide }) => [what, slide]),
    [['deleted slide', 's257']],
  );
  const both = await trip([
    { t: 'del', id: 's257' },
    { t: 'del', id: 's258' },
  ]);
  assert.deepEqual(Object.keys(both.again.slides), ['s256']);
  assert.ok(
    !Object.keys(both.parts).some((name) => /chart|book/.test(name)),
    'its chart goes with it',
  );
});

test('notes are written into a file that has none, and changed later', async () => {
  const note = (/** @type {string} */ text) => [{ runs: [{ text }] }];
  const first = await trip([
    set('s256', 'notes', note('Say hello')),
    set('s257', 'notes', note('And this')),
  ]);
  assert.deepEqual(first.again.slides.s256?.notes, note('Say hello'));
  assert.deepEqual(first.again.slides.s257?.notes, note('And this'));
  assert.equal(Object.keys(first.parts).filter((name) => /notesMaster\d/.test(name)).length, 2);
  assert.match(
    first.parts['ppt/presentation.xml'] ?? '',
    /<\/p:sldMasterIdLst><p:notesMasterIdLst/,
  );
  const next = await trip([set('s256', 'notes', note('Say goodbye'))], { file: first.out.file });
  assert.deepEqual(changedParts(first.out.file, next.out.file), [
    'ppt/notesSlides/notesSlide1.xml',
  ]);
});

test('title, theme, layouts and the layout of a slide are written', async () => {
  const { again, out, deck, file } = await trip((old) => [
    set(old.id, 'title', 'Renamed & more'),
    set(old.id, 'theme/colors/accent1', '#abcdef'),
    set(old.id, 'theme/fonts/minor', 'Verdana'),
    set('slideLayout1', 'name', 'Only a title'),
    set('slideLayout1', 'slots/title/box', { x: 1, y: 2, w: 3, h: 4 }),
    set('slideMaster1', 'slots/title/box/x', 120),
    set('s256', 'layout', 'slideLayout2'),
  ]);
  assert.deepEqual(out.report, []);
  for (const name of ['title', 'theme', 'layouts', 'masters'])
    assert.deepEqual(again[name], deck[name]);
  assert.equal(again.slides.s256?.layout, 'slideLayout2');
  assert.deepEqual(
    changedParts(file, out.file).filter((name) => name.includes('slides/')),
    ['ppt/slides/_rels/slide1.xml.rels'],
  );
});

test('what cannot be written is left out and named, and the rest goes on', async () => {
  const box = { x: 1, y: 2, w: 3, h: 4 };
  const { out, again } = await trip([
    add('s256', 'html', { order: '9', name: 'Demo', box, content: { type: 'html', code: '' } }),
    add('s256', 'lost', { order: '9', content: { type: 'text', paras: [] } }),
    add('s256', 'blank', { order: '9', box, content: { type: 'image', asset: 'none.png' } }),
    set('s256-2', 'content/paras', [
      { runs: [{ text: 'Ok', color: 'sky', link: 'javascript:alert(1)' }] },
    ]),
    set('s256-3', 'content/fill', 'url(#x)'),
    set('s256-5', 'content/label', 'Mine'),
    set('s256-6', 'glow', 5),
    set('s256-7', 'content/geom', 'blob'),
    set('s257-3', 'box', undefined),
    add('s256', 'fade', { block: 's256-2' }, 'builds'),
  ]);
  assert.deepEqual(out.report.map(({ what, block }) => `${block ?? ''} ${what}`).sort(), [
    ' builds',
    'blank image',
    'html html',
    'lost text',
    's256-2 the colour sky',
    's256-2 the link javascript:alert(1)',
    's256-3 content/fill',
    's256-5 content/label',
    's256-6 glow',
    's256-7 content/geom',
    's257-3 box',
  ]);
  assert.equal(again.slides.s256?.blocks['s256-2']?.content.paras[0].runs[0].text, 'Ok');
});

test('values that are no text, or that XML may not hold, break nothing', async () => {
  const { out, again } = await trip([
    set('s256-2', 'content/paras', [{ runs: [{ text: 'a\u0000b\ud800c]]>' }] }]),
    set('s256-3', 'content/paras', 'a text'),
    set('s256-3', 'name', 7),
    set('s258', 'notes', { no: 'list' }),
    set('s256', 'layout', 'nowhere'),
  ]);
  assert.deepEqual(out.report.map(({ what }) => what).sort(), [
    'characters that no file can hold',
    'content/paras',
    'layout',
    'name',
    'notes',
  ]);
  assert.equal(again.slides.s256?.blocks['s256-2']?.content.paras[0].runs[0].text, 'ab�c]]>');
});

test('a new slide is reported, and another original is refused', async () => {
  const file = talk();
  const { deck } = await importPptx(file);
  const more = {
    ...deck,
    slides: { ...deck.slides, n: { order: '9', layout: '', blocks: {}, builds: {} } },
  };
  const out = await exportPptx(more, {}, file);
  assert.deepEqual(
    out.report.map(({ what, slide }) => [what, slide]),
    [['slide', 'n']],
  );
  assert.deepEqual(partsOf(out.file), partsOf(file));
  const other = talk({ 'docProps/core.xml': texts['docProps/core.xml'].replace('A talk', 'B') });
  await assert.rejects(exportPptx(deck, {}, other), /not the file/);
});

test('the same deck always gives the same file', async () => {
  const change = [set('s256-2', 'content/paras', [{ runs: [{ text: 'Final' }] }])];
  const { deck, file, out } = await trip(change);
  assert.deepEqual((await exportPptx(deck, {}, file)).file, out.file);
});
