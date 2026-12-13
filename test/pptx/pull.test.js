import assert from 'node:assert/strict';
import { test } from 'node:test';
import { strToU8, zipSync } from 'fflate';
import { apply } from 'pptxkit';
import { exportPptx, importPptx, pull } from 'pptxkit/pptx';
import { add, assertSound, partsOf, set, trip } from './helpers.js';
import { talk } from './talk.js';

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
