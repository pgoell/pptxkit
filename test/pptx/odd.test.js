import assert from 'node:assert/strict';
import { test } from 'node:test';
import { openPackage } from 'pptxkit/pptx';
import { add, set, trip } from './made-up/helpers.js';
import { talk, texts } from './made-up/talk.js';

const slide1 = 'ppt/slides/slide1.xml';
const slide3 = 'ppt/slides/slide3.xml';
const drawing = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const words = (/** @type {string} */ text, more = {}) => [{ runs: [{ text }], ...more }];
const whats = (/** @type {{ report: { what: string }[] }} */ { report }) =>
  report.map(({ what }) => what);

/** The part with another prefix for what `a:` stands for. @param {keyof typeof texts} part */
const renamed = (part) =>
  texts[part]
    .replace(`xmlns:a="${drawing}"`, `xmlns:d="${drawing}" xmlns:a="urn:other"`)
    .replace(/<(\/?)a:/g, '<$1d:');

/** Every `a:` element has the drawing namespace around it. @param {string} text */
function assertBound(text) {
  for (const [, tag = ''] of text.matchAll(/(<a:[^>]*>)/g)) {
    const before = text.slice(0, text.indexOf(tag) + tag.length);
    assert.equal(before.match(/xmlns:a="([^"]*)"/g)?.at(-1), `xmlns:a="${drawing}"`, tag);
  }
}

test('a file with other prefixes is patched with names that mean the right thing', async () => {
  const file = talk(
    Object.fromEntries(
      /** @type {const} */ ([
        'ppt/theme/theme1.xml',
        'ppt/slideLayouts/slideLayout1.xml',
        slide3,
      ]).map((part) => [part, renamed(part)]),
    ),
  );
  const { out, parts, again } = await trip(
    (deck) => [
      set(deck.id, 'theme/colors/accent1', '#123456'),
      set('slideLayout1', 'slots/title/box', { x: 1, y: 2, w: 3, h: 4 }),
      set('s258-2', 'content/paras', words('Other', { align: 'right' })),
      set('s258-2', 'box', { x: 1, y: 2, w: 3, h: 4 }),
      set('s258-2', 'content/fill', 'accent1'),
    ],
    { file },
  );
  assert.deepEqual(out.report, []);
  for (const part of ['ppt/theme/theme1.xml', 'ppt/slideLayouts/slideLayout1.xml', slide3])
    assertBound(parts[part] ?? '');
  assert.equal(again.theme.colors.accent1, '#123456');
  assert.equal(again.slides.s258?.blocks['s258-2']?.content.fill, 'accent1');
});

test('a paragraph keeps the namespaces that it declares', async () => {
  const text = texts[slide3]
    .replace('<a:p>', `<a:p xmlns:d="${drawing}">`)
    .replace('<a:t>Back to the numbers</a:t>', '<d:t>Back to the numbers</d:t>');
  const same = [{ runs: [{ text: 'Back to the numbers', link: '#s257' }], align: 'right' }];
  const aligned = await trip([set('s258-2', 'content/paras', same)], {
    file: talk({ [slide3]: text }),
  });
  assert.ok(aligned.parts[slide3]?.includes(`<a:p xmlns:d="${drawing}"><a:pPr algn="r"/>`));
});

test('a text next to a changed one keeps its hidden look', async () => {
  const run = (/** @type {string} */ text, look = '') =>
    `<a:r><a:rPr lang="en"${look}/><a:t>${text}</a:t></a:r>`;
  const para = (/** @type {string} */ text, /** @type {string} */ bullet) =>
    `<a:p><a:pPr>${bullet}</a:pPr>${run(text)}</a:p>`;
  const number = '<a:buAutoNum type="arabicPeriod"/>';
  const paras = `<a:p>${run('H')}${run('2', ' baseline="-25000"')}${run('O')}</a:p>${para('Head', '<a:buNone/>')}${para('Step', number)}${para('Last', '<a:buChar char="x"/>')}`;
  const text = texts[slide3].replace(/<a:p>.*<\/a:p>/, paras);
  const water = {
    runs: [{ text: 'Note ', bold: true }, { text: 'H' }, { text: '2' }, { text: 'O!' }],
  };
  const { parts } = await trip(
    [set('s258-2', 'content/paras', [water, ...words('Step'), ...words('Last!')])],
    { file: talk({ [slide3]: text }) },
  );
  const after = parts[slide3] ?? '';
  assert.ok(after.includes(`${run('H')}${run('2', ' baseline="-25000"')}${run('O!')}`));
  assert.ok(after.includes(`${para('Step', number)}${para('Last!', '<a:buChar char="x"/>')}`));
});

test('a field keeps what belongs to it', async () => {
  const field = (/** @type {string} */ text) =>
    `<a:fld id="{A0000000-0000-4000-8000-000000000000}" type="slidenum"><a:rPr lang="en"/><a:pPr algn="ctr"/><a:t>${text}</a:t></a:fld>`;
  const text = texts[slide3].replace(/<a:r>.*<\/a:r>/, field('1'));
  const { parts } = await trip(
    [set('s258-2', 'content/paras', [{ runs: [{ text: '2', field: 'slidenum' }] }])],
    { file: talk({ [slide3]: text }) },
  );
  assert.ok(parts[slide3]?.includes(field('2')));
});

test('a comment is no text, and an attribute is not looked for in another', async () => {
  const text = texts[slide3]
    .replace('Back to', 'Back<!-- <![CDATA[ secret ]]> --> <![CDATA[<to>]]>')
    .replace('name="Title 1"', `descr="has name='x' in it" name="Title 1"`);
  const { before, parts, again } = await trip(
    [set('s258-2', 'name', "a hidden='1'"), set('s258-2', 'hidden', true)],
    { file: talk({ [slide3]: text }) },
  );
  assert.equal(
    before.slides.s258?.blocks['s258-2']?.content.paras[0].runs[0].text,
    'Back <to> the numbers',
  );
  assert.ok(parts[slide3]?.includes(`descr="has name='x' in it" name="a hidden='1'" hidden="1"`));
  const lines = await trip([set('s258-2', 'alt', 'one\ntwo')]);
  assert.ok(lines.parts[slide3]?.includes('descr="one&#10;two"'));
  assert.equal(again.slides.s258?.blocks['s258-2']?.hidden, true);
});

test('numbers and names that a file cannot hold are refused and named', async () => {
  const box = { x: 1, y: 2, w: 3, h: 4 };
  const { out, again } = await trip([
    set('s256-4', 'box', { ...box, x: 1e300 }),
    set('s256-3', 'box', { ...box, rot: 1e20 }),
    set('slideLayout2', 'slots/title/box', { x: 'left' }),
    set('s256-2', 'content/paras', [{ runs: [{ text: 'x', size: { toString: null } }] }]),
    set('s256-2', 'toString', 1),
    set('s256-2', 'content/constructor', 1),
    set('s256-3', 'content/paras', [
      { runs: [{ text: 'x', link: 'https://e.com/\u0001' }] },
      { runs: [] },
    ]),
    add('s256', 'constructor', { order: '9', box, content: { type: 'text', paras: words('ok') } }),
    add('s256', 'far', {
      order: '9',
      slot: { type: 'body', idx: 1e21 },
      content: { type: 'text' },
    }),
    add('s256', 'toString', {
      order: '9',
      box,
      content: { type: 'image', asset: { toString: null } },
    }),
  ]);
  assert.deepEqual(whats(out).sort(), [
    'box',
    'box',
    'content/constructor',
    'content/paras',
    'image',
    'layouts/slideLayout2/slots/title',
    'text',
    'the link https://e.com/\u0001',
    'toString',
  ]);
  assert.equal(again.slides.s256?.blocks['s256-4']?.box?.x, 1500);
  assert.equal(Object.keys(again.slides.s256?.blocks ?? {}).length, 7);
});

test('a block that became something that cannot be written stays as it was', async () => {
  const { file, out } = await trip([set('s256-4', 'content', { type: 'widget' })]);
  assert.deepEqual(whats(out), ['widget']);
  assert.deepEqual(out.file, file);
  const made = await trip([set('s256-3', 'content', { type: 'shape', geom: 'rect' })]);
  assert.deepEqual(whats(made.out), ['content/type']);
  assert.ok(!made.parts[slide1]?.includes('spid="3"'));
});

test('an embedded object that moves to another slide stays where it was', async () => {
  const object = texts['ppt/slides/slide2.xml'].replace(
    /<c:chart [^>]*>/,
    '<p:oleObj r:id="rId3"/>',
  );
  const { out, again } = await trip(
    (deck) => {
      const block = deck.slides.s257?.blocks['s257-3'];
      return [{ t: 'del', id: 's257-3' }, add('s258', 's257-3', block)];
    },
    { file: talk({ 'ppt/slides/slide2.xml': object }) },
  );
  assert.deepEqual(whats(out).sort(), ['foreign', 'moved block']);
  assert.equal(Object.keys(again.slides.s257?.blocks ?? {}).length, 2);
});

test('an animation that is there twice, or that another one waits for, goes whole', async () => {
  const timing = /<p:timing>.*<\/p:timing>/.exec(texts[slide1])?.[0] ?? '';
  const both = `<mc:AlternateContent xmlns:mc="urn:mc"><mc:Choice Requires="p">${timing}</mc:Choice><mc:Fallback>${timing}</mc:Fallback></mc:AlternateContent>`;
  const twice = await trip([{ t: 'del', id: 's256-3' }], {
    file: talk({ [slide1]: texts[slide1].replace(timing, both) }),
  });
  assert.equal(twice.parts[slide1]?.match(/presetID/g)?.length, 2);

  const last =
    /<p:cTn id="(\d+)" fill="hold"><p:stCondLst><p:cond delay="indefinite"\/><\/p:stCondLst>(?!.*delay="indefinite")/.exec(
      timing,
    )?.[1];
  const waits = texts[slide1].replace(
    '<p:cond delay="indefinite"/>',
    `<p:cond evt="onEnd" delay="0"><p:tn val="${last}"/></p:cond>`,
  );
  const { parts, out } = await trip([{ t: 'del', id: 's256-4' }], {
    file: talk({ [slide1]: waits }),
  });
  assert.ok(!parts[slide1]?.includes('<p:tn '));
  assert.equal(parts[slide1]?.match(/presetID/g)?.length, 1);
  assert.deepEqual(whats(out), ['animation']);
});

test('a slide stays if the notes of another, or a slide that stays, link to it', async () => {
  const noted = await trip([set('s256', 'notes', [{ runs: [{ text: 'Go', link: '#s258' }] }])]);
  const kept = await trip(
    [
      { t: 'del', id: 's258' },
      { t: 'del', id: 's257' },
    ],
    { file: noted.out.file },
  );
  assert.deepEqual(Object.keys(kept.again.slides), ['s256', 's257', 's258']);
  assert.deepEqual(whats(kept.out), ['deleted slide', 'deleted slide']);
});

test('a link that only a copy brought does not hold a slide', async () => {
  const { out, again } = await trip((deck) => {
    const copy = structuredClone(deck.slides.s258?.blocks['s258-2']);
    if (copy) delete copy.content.paras[0].runs[0].link;
    return [add('s256', 'copy', copy), { t: 'del', id: 's258' }, { t: 'del', id: 's257' }];
  });
  assert.deepEqual(out.report, []);
  assert.deepEqual(Object.keys(again.slides), ['s256']);
});

test('two masters that share a theme do not share a change', async () => {
  const master = 'ppt/slideMasters/slideMaster1.xml';
  const links = 'ppt/slideMasters/_rels/slideMaster1.xml.rels';
  const second = (/** @type {string} */ text) => text.replaceAll('slideMaster1', 'slideMaster2');
  const type = /<Override PartName="\/ppt\/slideMasters[^>]*>/.exec(
    texts['[Content_Types].xml'],
  )?.[0];
  const file = talk({
    '[Content_Types].xml': texts['[Content_Types].xml'].replace(
      '</Types>',
      `${second(type ?? '')}</Types>`,
    ),
    [second(master)]: texts[master].replace(/<p:sldLayoutIdLst>.*<\/p:sldLayoutIdLst>/, ''),
    [second(links)]: texts[links].replace(/<Relationship Id="rId[12]"[^>]*>/g, ''),
    'ppt/presentation.xml': texts['ppt/presentation.xml'].replace(
      '</p:sldMasterIdLst>',
      '<p:sldMasterId id="2147483700" r:id="rId9"/></p:sldMasterIdLst>',
    ),
    'ppt/_rels/presentation.xml.rels': texts['ppt/_rels/presentation.xml.rels'].replace(
      '</Relationships>',
      '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster2.xml"/></Relationships>',
    ),
  });
  const { again, out } = await trip((deck) => [set(deck.id, 'theme/colors/accent1', '#123456')], {
    file,
  });
  assert.deepEqual(out.report, []);
  assert.equal(again.theme.colors.accent1, '#123456');
  assert.equal(again.masters.slideMaster2?.theme.colors.accent1, '#222222');
});

test('a copied group gets new ids inside, and a version its namespace', async () => {
  const picture = /<p:pic>.*<\/p:pic>/.exec(texts[slide1])?.[0] ?? '';
  const group = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="8" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${picture}</p:grpSp>`;
  const text = texts[slide1]
    .replace(picture, group)
    .replace('<p:sld ', '<p:sld xmlns:p14="urn:p14" ')
    .replace('Requires="a14"', 'Requires="p14"');
  const { parts } = await trip(
    (deck) => [
      add('s256', 'group', { ...deck.slides.s256?.blocks['s256-8'], order: '9' }),
      add('s258', 'formula', { ...deck.slides.s256?.blocks['s256-6'], order: '9' }),
    ],
    { file: talk({ [slide1]: text }) },
  );
  const ids = [...(parts[slide1] ?? '').matchAll(/creationId [^>]* id="([^"]*)"/g)].map(
    ([, id]) => id,
  );
  assert.equal(new Set(ids).size, ids.length);
  assert.ok(parts[slide3]?.includes('xmlns:p14="urn:p14"'));
});

test('a copied part takes a name that no folder has', async () => {
  const file = talk({ 'ppt/charts/chart2.xml/leaf.xml': '<leaf/>' });
  const { out } = await trip(
    (deck) => [add('s258', 'copy', { ...deck.slides.s257?.blocks['s257-3'], order: '9' })],
    { file },
  );
  assert.ok((await openPackage(out.file)).parts().includes('ppt/charts/chart3.xml'));
});

test('a character that no file can hold is named, and a soft break is a break', async () => {
  const { out, again } = await trip([
    set('s256-2', 'content/paras', words('a\u0001b\vc')),
    set('s256-3', 'content/fill', '#ff0000+alpha:-5'),
    set('s258', 'notes', undefined),
  ]);
  assert.deepEqual(whats(out), ['characters that no file can hold', 'content/fill']);
  assert.equal(again.slides.s256?.blocks['s256-2']?.content.paras[0].runs[0].text, 'ab\nc');
  assert.deepEqual(Object.keys(again.slides.s258?.blocks ?? {}).length, 1);
  assert.ok(!(await openPackage(out.file)).parts().some((part) => part.includes('notes')));
});
