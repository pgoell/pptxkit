import assert from 'node:assert/strict';
import { test } from 'node:test';
import { strToU8, zipSync } from 'fflate';
import { apply } from 'pptxkit';
import { exportPptx, importPptx, pull } from 'pptxkit/pptx';
import { add, assertSound, partsOf, set, trip } from './made-up/helpers.js';
import { talk } from './made-up/talk.js';

/**
 * The file as another program writes it: attributes in another order and other
 * quotes, no `<a/>`, and parts under other names. `change` edits the slides first.
 *
 * @param {Uint8Array} file
 * @param {(text: string, name: string) => string} [change]
 */
function saved(file, change = (text) => text) {
  const rename = (/** @type {string} */ text) =>
    text
      .replace(/slideLayout(\d)\.xml/g, 'slideLayout1$1.xml')
      .replace(/image(\d)\.png/g, 'image7$1.png');
  const rewrite = (/** @type {string} */ text) =>
    text.replace(/<([\w:]+)((?:\s+[\w:]+="[^"]*")*)\s*(\/?)>/g, (_, tag, list, empty) => {
      const attributes = (list.match(/\s+[\w:]+="[^"]*"/g) ?? []).reverse().join('');
      const quoted = attributes.includes("'") ? attributes : attributes.replaceAll('"', "'");
      return `<${tag}${quoted}>${empty ? `</${tag}>` : ''}`;
    });
  return zipSync(
    Object.fromEntries(
      Object.entries(partsOf(file)).map(([name, text]) => {
        if (!/\.(xml|rels)$/.test(name))
          return [rename(name), Uint8Array.from(text, (letter) => letter.charCodeAt(0))];
        const edited = name.startsWith('ppt/slides/slide') ? change(text, name) : text;
        return [rename(name), strToU8(rewrite(rename(edited)))];
      }),
    ),
  );
}

const move = (/** @type {string} */ text) =>
  text.replace('<a:off x="9525000" y="317500"/>', '<a:off x="9525000" y="6350"/>');

test('a file that was only saved again gives no edit, and every shape is found', async () => {
  const { out } = await trip([set('s256-2', 'content/paras', [{ runs: [{ text: 'Final' }] }])]);
  const back = saved(out.file);
  await assertSound(back);
  const { tx, report, matched, assets } = await pull(out, back);
  assert.deepEqual([tx.ops, report, assets], [[], [], {}]);
  assert.deepEqual(matched, { shapes: 9, found: 9, creationIds: 3, kept: 3 });
});

test('one edited box is one operation, and merges with what an agent did meanwhile', async () => {
  const { deck, out } = await trip([
    set('s256-2', 'content/paras', [{ runs: [{ text: 'Final' }] }]),
  ]);
  const { tx } = await pull(out, saved(out.file, move));
  assert.deepEqual(tx.ops, [set('s256-4', 'box', { x: 1500, y: 1, w: 300, h: 100 })]);
  assert.deepEqual([tx.base, tx.actor, tx.onStale], [1, null, 'skip']);

  const agent = apply(deck, {
    id: 'agent',
    actor: 'agent',
    base: 1,
    ops: [set('s256-4', 'name', 'Our logo'), set('s256-3', 'box/x', 5)],
    onStale: 'refuse',
  });
  const log = agent.entry ? [agent.entry] : [];
  const merged = apply(agent.deck, tx, log);
  assert.deepEqual(merged.refused, []);
  const blocks = merged.deck.slides.s256?.blocks ?? {};
  assert.deepEqual(
    [blocks['s256-4']?.name, blocks['s256-4']?.box?.y, blocks['s256-3']?.box?.x],
    ['Our logo', 1, 5],
  );
});

test('blocks with ids of their own are found again, also if their shape ids change', async () => {
  const box = { x: 5, y: 6, w: 70, h: 80 };
  const note = {
    order: '25',
    name: 'Note',
    box,
    content: { type: 'text', paras: [{ runs: [{ text: 'Hi' }] }] },
  };
  const { out } = await trip([add('s256', 'mine', note)]);
  const shape = out.map.mine?.shape;
  const back = saved(out.file, (text) =>
    text
      .replace(`<p:cNvPr id="${shape}"`, '<p:cNvPr id="77"')
      .replace('<a:t>Hi</a:t>', '<a:t>Ho</a:t>'),
  );
  const { tx } = await pull(out, back);
  assert.deepEqual(tx.ops, [set('mine', 'content/paras', [{ runs: [{ text: 'Ho' }] }])]);
});

test('shapes that are added, deleted and put in front are just that', async () => {
  const { deck, out, file } = await trip([]);
  const back = saved(out.file, (text, name) => {
    if (!name.endsWith('slide1.xml')) return text;
    const title = text.slice(text.indexOf('<p:sp>'), text.indexOf('</p:sp>') + 7);
    const picture = text.slice(text.indexOf('<p:pic>'), text.indexOf('</p:pic>') + 8);
    const added = title
      .replace('id="2"', 'id="30"')
      .replace('type="title"', 'type="body" idx="4"')
      .replace('>Dra<', '>New <');
    const art = text.slice(
      text.indexOf('<p:graphicFrame>'),
      text.indexOf('</p:graphicFrame>') + 17,
    );
    const another = art.replace('id="5"', 'id="31"').replace('y="4572000"', 'y="1"');
    return text
      .replace(title, title + added)
      .replace(picture, '')
      .replace('</p:spTree>', `${another}</p:spTree>`);
  });
  const { tx, report, matched } = await pull(out, back);
  const [gone, fresh] = tx.ops;
  assert.equal(tx.ops.length, 2);
  assert.deepEqual(gone, { t: 'del', id: 's256-4' });
  assert.ok(fresh?.t === 'add' && fresh.node.order > '1' && fresh.node.order < '2');
  assert.equal(fresh.node.content.paras[0].runs[0].text, 'New ft');
  assert.equal(fresh.node.src, undefined);
  assert.deepEqual(
    report.map(({ what }) => what),
    ['text', 'SmartArt'],
  );
  assert.equal(matched.found, 8);
  const merged = apply(deck, tx, []);
  assert.deepEqual(merged.refused, []);
  await assertSound((await exportPptx(merged.deck, {}, file)).file);
});

test('slides that change places, go or come are told apart', async () => {
  const { out } = await trip([]);
  const parts = partsOf(out.file);
  const list =
    '<p:sldId id="256" r:id="rId2"/><p:sldId id="257" r:id="rId3"/><p:sldId id="258" r:id="rId4"/>';
  const edited = { ...parts };
  edited['ppt/presentation.xml'] = (parts['ppt/presentation.xml'] ?? '').replace(
    list,
    '<p:sldId id="257" r:id="rId3"/><p:sldId id="256" r:id="rId2"/><p:sldId id="300" r:id="rId4"/>',
  );
  const { tx, report } = await pull(out, saved(zipOf(edited)));
  const [gone, ...others] = tx.ops;
  assert.deepEqual(gone, { t: 'del', id: 's258' });
  const added = others.find(({ t }) => t === 'add');
  assert.ok(added?.t === 'add' && added.in === 'slides' && added.node.layout === 'slideLayout1');
  assert.equal(others.filter(({ t }) => t === 'set').length, 1, 'one slide moved, not two');
  assert.deepEqual(
    report.map(({ what }) => what),
    ['slide', 'text'],
  );
});

/** @param {Record<string, string>} parts */
const zipOf = (parts) =>
  zipSync(
    Object.fromEntries(
      Object.entries(parts).map(([name, text]) => [
        name,
        /\.(xml|rels)$/.test(name) ? strToU8(text) : Uint8Array.from(text, (c) => c.charCodeAt(0)),
      ]),
    ),
  );

test('a picture from the edited file comes with its bytes', async () => {
  const { out } = await trip([]);
  const parts = { ...partsOf(out.file), 'ppt/media/image1.png': 'another picture' };
  const { tx, assets } = await pull(out, zipOf(parts));
  const [name = ''] = Object.keys(assets);
  assert.deepEqual(tx.ops, [set('s256-4', 'content/asset', name)]);
  assert.equal(new TextDecoder().decode(assets[name]), 'another picture');
});

test('a slide that could not be deleted is not pulled back in', async () => {
  const { out } = await trip([{ t: 'del', id: 's257' }]);
  const { tx } = await pull(out, saved(out.file, move));
  assert.deepEqual(tx.ops, [set('s256-4', 'box', { x: 1500, y: 1, w: 300, h: 100 })]);
});

test('what the export left out is not taken for deleted', async () => {
  const box = { x: 1, y: 2, w: 3, h: 4 };
  const html = { order: '9', box, content: { type: 'html', code: '<b>' } };
  const { out } = await trip([add('s256', 'html', html)]);
  assert.equal(out.report.length, 1);
  assert.deepEqual((await pull(out, saved(out.file))).tx.ops, []);
});

test('importing what was exported gives the deck again', async () => {
  const file = talk();
  const { deck } = await importPptx(file);
  const out = await exportPptx(deck, {}, file);
  assert.deepEqual({ ...(await importPptx(out.file)).deck, id: '' }, { ...deck, id: '' });
});

const picture = (/** @type {string} */ text) => /<p:pic>.*<\/p:pic>/.exec(text)?.[0] ?? '';

test('a copy of a picture does not take the edits of the original', async () => {
  const { deck, out } = await trip([]);
  const back = saved(out.file, (text) => {
    const copy = picture(text)
      .replace('id="4" name="Logo"', 'id="40" name="Copy"')
      .replace('x="9525000"', 'x="6350"');
    return text.replace('<p:pic>', `${copy}<p:pic>`);
  });
  const { tx } = await pull(out, back);
  assert.deepEqual(
    tx.ops.map(({ t }) => t),
    ['add'],
  );
  assert.deepEqual(apply(deck, tx, []).refused, []);
});

test('a chart that was moved to another slide is moved, and not lost', async () => {
  const file = talk();
  const first = await trip([set('s257-3', 'box/x', 101)], { file });
  const parts = partsOf(first.out.file);
  const from = 'ppt/slides/slide2.xml';
  const to = 'ppt/slides/slide3.xml';
  const chart = /<p:graphicFrame>.*<\/p:graphicFrame>/.exec(parts[from] ?? '')?.[0] ?? '';
  const links = 'ppt/slides/_rels/slide3.xml.rels';
  const link =
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>';
  const { tx, report } = await pull(
    first.out,
    zipOf({
      ...parts,
      [from]: (parts[from] ?? '').replace(chart, ''),
      [to]: (parts[to] ?? '').replace('</p:spTree>', `${chart}</p:spTree>`),
      [links]: (parts[links] ?? '').replace('</Relationships>', `${link}</Relationships>`),
    }),
  );
  assert.deepEqual(report, []);
  const merged = apply(first.deck, tx, []);
  assert.deepEqual(merged.refused, []);
  const out = await exportPptx(merged.deck, {}, file);
  await assertSound(out.file);
  const { deck } = await importPptx(out.file);
  const labels = Object.values(deck.slides).map(
    ({ blocks }) => Object.values(blocks).filter(({ content }) => content.label === 'chart').length,
  );
  assert.deepEqual(labels, [0, 0, 1]);
});

test('shapes that were grouped stay in the deck, and the report says so', async () => {
  const { out } = await trip([]);
  const back = saved(out.file, (text, file) =>
    !file.endsWith('slide1.xml')
      ? text
      : text.replace(
          picture(text),
          `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="50" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${picture(text)}</p:grpSp>`,
        ),
  );
  const { tx, report } = await pull(out, back);
  assert.deepEqual(tx.ops, []);
  assert.deepEqual(
    report.map(({ what, block }) => [what, block]),
    [
      ['group', undefined],
      ['image', 's256-4'],
    ],
  );
});

test('a layout that came in between does not take the place of an old one', async () => {
  const { deck, out } = await trip([]);
  const parts = partsOf(out.file);
  const low = parts['ppt/slideLayouts/slideLayout2.xml'] ?? '';
  const { tx } = await pull(
    out,
    zipOf({
      ...parts,
      'ppt/slideLayouts/slideLayout1.xml': low,
      'ppt/slideLayouts/slideLayout2.xml': low.replace('Title low', 'Blank'),
    }),
  );
  const { deck: merged } = apply(deck, tx, []);
  const names = Object.values(merged.layouts).map(({ name }) => name);
  assert.deepEqual(names, ['Title low', 'Blank']);
  assert.equal(merged.layouts[merged.slides.s256?.layout ?? '']?.name, 'Title low');
});

test('an order without room is made anew, and a new animation is reported', async () => {
  const { deck, out } = await trip([set('s256-2', 'order', '1'), set('s256-3', 'order', '10')]);
  const added = picture(partsOf(out.file)['ppt/slides/slide1.xml'] ?? '').replace(
    'id="4"',
    'id="60"',
  );
  const back = saved(out.file, (text, name) =>
    name.endsWith('slide1.xml')
      ? text.replace('</p:sp>', `</p:sp>${added}`)
      : text
          .replace('</p:clrMapOvr>', '</p:clrMapOvr><p:timing/>')
          .replace('show="0"', 'show="false"'),
  );
  const { tx, report } = await pull(out, back);
  assert.ok(!tx.ops.some((op) => op.t === 'set' && op.path === 'hidden'));
  assert.deepEqual(
    report.map(({ what }) => what).filter((what) => what === 'animation'),
    ['animation', 'animation'],
  );
  const blocks = Object.values(apply(deck, tx, []).deck.slides.s256?.blocks ?? {});
  const names = blocks.sort((a, b) => (a.order < b.order ? -1 : 1)).map(({ name }) => name);
  assert.deepEqual(names.slice(0, 3), ['Title 1', 'Logo', 'Points']);
});
