import assert from 'node:assert/strict';
import { test } from 'node:test';
import { parseDeck } from 'pptxkit';
import { importPptx, openPackage } from 'pptxkit/pptx';
import { set, trip } from './made-up/helpers.js';
import { talk, texts } from './made-up/talk.js';

const slide1 = 'ppt/slides/slide1.xml';

test('a file becomes a deck that can be checked, with the same ids each time', async () => {
  const [a, b] = [await importPptx(talk()), await importPptx(talk())];
  parseDeck(a.deck);
  assert.deepEqual({ ...a.deck, id: '' }, { ...b.deck, id: '' });
  assert.equal(a.deck.title, 'A talk');
  assert.deepEqual(a.deck.size, { w: 1920, h: 1080 });
  assert.deepEqual(Object.keys(a.deck.slides), ['s256', 's257', 's258']);
  assert.equal(a.deck.slides.s257?.hidden, true);
  assert.equal(a.deck.theme.colors.accent1, '#222222');
  assert.deepEqual(a.deck.theme.fonts, { major: 'Georgia', minor: 'Arial' });
  assert.equal(a.deck.layouts.slideLayout2?.slots.title.box.y, 800);
});

test('a text says its look, and a word that a spell checker split is whole', async () => {
  const { deck } = await importPptx(talk());
  const blocks = deck.slides.s256?.blocks ?? {};
  assert.deepEqual(blocks['s256-2']?.content.paras, [{ runs: [{ text: 'Draft' }] }]);
  assert.equal(blocks['s256-2']?.box, undefined, 'a placeholder keeps the place of its layout');
  assert.deepEqual(blocks['s256-3'], {
    order: '2',
    src: 's256-3',
    name: 'Points',
    alt: 'Two points',
    box: { x: 100, y: 300, w: 800, h: 400, rot: 90 },
    content: {
      type: 'text',
      fill: 'accent1+lumMod:75000',
      paras: [
        {
          runs: [
            { text: 'One ', bold: true, size: 48, color: '#1f3864', font: 'Georgia' },
            { text: 'link', size: 48, link: 'https://example.com/?a=1&b=2' },
            { text: '\n& more', size: 48 },
          ],
        },
        { runs: [{ text: 'Two' }], level: 1, align: 'center' },
      ],
    },
  });
  assert.equal(deck.slides.s258?.blocks['s258-2']?.content.paras[0].runs[0].link, '#s257');
});

test('the report names every foreign shape, and what plays', async () => {
  const { report } = await importPptx(talk());
  assert.deepEqual(
    report.map(({ what, slide, block }) => [what, slide, block]),
    [
      ['animation', 's256', undefined],
      ['transition', 's256', undefined],
      ['SmartArt', 's256', 's256-5'],
      ['shape with a formula', 's256', 's256-6'],
      ['chart', 's257', 's257-3'],
    ],
  );
});

test('a file that is no presentation, or a Strict one, is refused', async () => {
  const strict = texts['ppt/presentation.xml'].replace(
    'http://schemas.openxmlformats.org/presentationml/2006/main',
    'http://purl.oclc.org/ooxml/presentationml/main',
  );
  await assert.rejects(importPptx(talk({ 'ppt/presentation.xml': strict })), /Strict/);
  const document = '<w:document xmlns:w="urn:w"/>';
  await assert.rejects(importPptx(talk({ 'ppt/presentation.xml': document })), /no slides/);
  const broken = texts[slide1].replace('</p:cSld>', '');
  await assert.rejects(importPptx(talk({ [slide1]: broken })), /closes nothing/);
});

test('a formula in a text makes the shape foreign, and a width below zero is none', async () => {
  const odd = texts[slide1]
    .replace('<a:t>Two</a:t></a:r>', '<a:t>Two</a:t></a:r><a14:m xmlns:a14="urn:a14"/>')
    .replace(/cx="1905000"/, 'cx="-5"');
  const { deck } = await importPptx(talk({ [slide1]: odd }));
  const blocks = deck.slides.s256?.blocks ?? {};
  assert.equal(blocks['s256-3']?.content.type, 'foreign');
  assert.equal(blocks['s256-4']?.box?.w, 0);
  parseDeck(deck);
});

test('notes with a formula are named, and a slide hidden in other words is hidden', async () => {
  const { out } = await trip([set('s257', 'notes', [{ runs: [{ text: 'Say' }] }])]);
  const pptx = await openPackage(out.file);
  const [notes = ''] = pptx.parts().filter((part) => /notesSlide\d/.test(part));
  pptx.write(
    notes,
    (await pptx.text(notes)).replace('</a:p>', '<a14:m xmlns:a14="urn:a14"/></a:p>'),
  );
  const slide = 'ppt/slides/slide2.xml';
  pptx.write(slide, (await pptx.text(slide)).replace('show="0"', 'show="false"'));
  const { deck, report } = await importPptx(await pptx.save());
  assert.equal(deck.slides.s257?.hidden, true);
  assert.ok(report.some(({ what, slide: id }) => what === 'notes' && id === 's257'));
});
