import assert from 'node:assert/strict';
import { test } from 'node:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { openPackage } from 'pptxkit/pptx';
import { deck, parts } from './pptx/made-up/parts.js';

const slide = 'ppt/slides/slide1.xml';
const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/**
 * The names of entries that differ, read by another zip library.
 *
 * @param {Uint8Array} before
 * @param {Uint8Array} after
 */
function differences(before, after) {
  const [a, b] = [unzipSync(before), unzipSync(after)];
  return [...new Set([...Object.keys(a), ...Object.keys(b)])].filter(
    (name) => Buffer.compare(a[name] ?? Buffer.alloc(0), b[name] ?? Buffer.alloc(0)) !== 0,
  );
}

/** @param {Record<string, string | Uint8Array>} extra */
const deckWith = (extra) =>
  zipSync({
    ...parts,
    ...Object.fromEntries(
      Object.entries(extra).map(([name, value]) => [
        name,
        typeof value === 'string' ? strToU8(value) : value,
      ]),
    ),
  });

/**
 * A deck with 4-byte fields of its zip directory overwritten for one entry.
 *
 * @param {string} name
 * @param {number} field
 * @param {number} value
 */
function deckWithDirectoryField(name, field, value) {
  const file = Buffer.from(deck());
  const at = file.lastIndexOf(name) - 46;
  file.writeUInt32LE(value, at + field);
  return new Uint8Array(file);
}

test('opening and saving gives the same file', async () => {
  const file = deck();
  const saved = await (await openPackage(file)).save();
  assert.deepEqual(saved, file);
});

test('a part read as text and written back leaves every part the same', async () => {
  const pptx = await openPackage(deck());
  for (const name of pptx.parts().filter((part) => part.endsWith('.xml'))) {
    pptx.write(name, await pptx.text(name));
  }
  const saved = await pptx.save();
  assert.deepEqual(differences(deck(), saved), []);
  assert.deepEqual(Object.keys(unzipSync(saved)), Object.keys(parts));
});

test('a change to one part changes no other part, and nothing around the change', async () => {
  const pptx = await openPackage(deck());
  const text = await pptx.text(slide);
  pptx.write(slide, text.replace('Caf\u00e9', 'Tee'));
  const saved = await pptx.save();
  assert.deepEqual(differences(deck(), saved), [slide]);
  const expected = Buffer.from(parts[slide]).toString('latin1').replace('Caf\u00c3\u00a9', 'Tee');
  assert.equal(
    Buffer.from(/** @type {Uint8Array} */ (unzipSync(saved)[slide])).toString('latin1'),
    expected,
  );
});

test('an untouched part is not packed again', async () => {
  const pptx = await openPackage(deck());
  pptx.write(slide, 'changed');
  const saved = Buffer.from(await pptx.save());
  assert.ok(saved.includes(Buffer.from(parts['ppt/media/image1.PNG'])));
});

test('the same change gives the same file', async () => {
  const save = async () => {
    const pptx = await openPackage(deck());
    pptx.add('ppt/media/image2.png', new Uint8Array([1, 2, 3]), 'image/png');
    return pptx.save();
  };
  assert.deepEqual(await save(), await save());
});

test('parts, types and links', async () => {
  const pptx = await openPackage(deck());
  assert.deepEqual(pptx.parts(), [
    'ppt/presentation.xml',
    slide,
    'ppt/notesSlides/notesSlide1.xml',
    'ppt/charts/chart1.xml',
    'ppt/media/image1.PNG',
  ]);
  assert.match(pptx.contentType(slide) ?? '', /slide\+xml$/);
  assert.equal(pptx.contentType('ppt/media/image1.png'), 'image/png');
  assert.equal(pptx.links('')[0]?.part, 'ppt/presentation.xml');
  assert.equal(pptx.links('ppt/presentation.xml')[0]?.part, slide);
  assert.deepEqual(
    pptx.links(slide).map(({ id, part, external, target }) => [id, part, external, target]),
    [
      ['rId1', 'ppt/notesSlides/notesSlide1.xml', false, '../notesSlides/notesSlide1.xml'],
      ['rId2', 'ppt/charts/chart1.xml', false, '../charts/chart1.xml'],
      ['rId3', 'ppt/media/image1.PNG', false, '../media/image1.png'],
      ['rId7', undefined, true, 'https://example.com/?a=1&b=2'],
      ['rId8', undefined, false, '../../../../outside.png'],
    ],
  );
});

test('a new part with a link is found again after a save', async () => {
  const pptx = await openPackage(deck());
  const chart = 'ppt/charts/chart1.xml';
  pptx.add('ppt/embeddings/data.bin', new Uint8Array([1, 2, 3]), 'application/x-made-up');
  const id = pptx.link(chart, `${office}/package`, { part: 'ppt/embeddings/data.bin' });
  const web = pptx.link(slide, `${office}/hyperlink`, { address: 'https://example.com/?q="a"&b' });
  const saved = await pptx.save();
  assert.deepEqual(differences(deck(), saved), [
    '[Content_Types].xml',
    'ppt/slides/_rels/slide1.xml.rels',
    'ppt/embeddings/data.bin',
    'ppt/charts/_rels/chart1.xml.rels',
  ]);

  const again = await openPackage(saved);
  assert.equal(again.contentType('ppt/embeddings/data.bin'), 'application/x-made-up');
  assert.deepEqual(await again.read('ppt/embeddings/data.bin'), new Uint8Array([1, 2, 3]));
  assert.deepEqual(again.links(chart), [
    {
      id,
      type: `${office}/package`,
      target: '../embeddings/data.bin',
      external: false,
      part: 'ppt/embeddings/data.bin',
    },
  ]);
  assert.equal(again.links(slide).length, 6);
  assert.equal(
    again.links(slide).find((link) => link.id === web)?.target,
    'https://example.com/?q="a"&b',
  );
});

test('removing a part and its link leaves no trace of it', async () => {
  const pptx = await openPackage(deck());
  pptx.unlink('ppt/presentation.xml', 'rId1');
  pptx.remove(slide);
  const left = unzipSync(await pptx.save());
  assert.ok(!(slide in left) && !('ppt/slides/_rels/slide1.xml.rels' in left));
  for (const content of Object.values(left))
    assert.ok(!strFromU8(content).includes('slides/slide1.xml'));
  assert.throws(() => pptx.links(slide), /No part/);
});

test('removing a part that has no type of its own is saved', async () => {
  const pptx = await openPackage(deck());
  pptx.remove('ppt/media/image1.PNG');
  assert.deepEqual(differences(deck(), await pptx.save()), ['ppt/media/image1.PNG']);
});

test('an index with a namespace prefix is extended in kind', async () => {
  const file = deckWith({
    'ppt/charts/_rels/chart1.xml.rels':
      '<r:Relationships xmlns:r="http://schemas.openxmlformats.org/package/2006/relationships" />',
  });
  const pptx = await openPackage(file);
  pptx.link('ppt/charts/chart1.xml', `${office}/image`, { part: 'ppt/media/image1.PNG' });
  const rels = strFromU8(
    /** @type {Uint8Array} */ (unzipSync(await pptx.save())['ppt/charts/_rels/chart1.xml.rels']),
  );
  assert.match(
    rels,
    /^<r:Relationships [^>]+"><r:Relationship Id="rId1" [^>]+\/><\/r:Relationships>$/,
  );
});

test('parts that do not exist, or already do, are refused', async () => {
  const pptx = await openPackage(deck());
  await assert.rejects(pptx.read('ppt/none.xml'), /No part/);
  assert.throws(() => pptx.write('[Content_Types].xml', ''), /No part/);
  assert.throws(() => pptx.add('ppt/media/IMAGE1.png', '', 'image/png'), /already/);
  for (const name of ['ppt/slides', `${slide}/x.xml`, 'PPT']) {
    assert.throws(() => pptx.add(name, '', 'application/xml'), /cannot lie inside/, name);
  }
  for (const name of ['', '../x.xml', '/x.xml', 'a//b.xml', 'a/', 'a\\b.xml']) {
    assert.throws(() => pptx.add(name, '', 'application/xml'), /Not a part name/, name);
  }
});

test('an entry name that points outside its folder is refused', async () => {
  for (const name of [
    '../evil.xml',
    'ppt/../../evil.xml',
    '/etc/evil',
    'C:/evil',
    '..\\evil.xml',
  ]) {
    await assert.rejects(openPackage(deckWith({ [name]: 'x' })), /Unsafe zip entry name/, name);
  }
});

test('two entries that differ only by case are refused', async () => {
  await assert.rejects(openPackage(deckWith({ 'PPT/presentation.xml': 'x' })), /Two zip entries/);
});

test('a file that unpacks past the limit is refused before it is unpacked', async () => {
  const file = deckWith({ 'ppt/media/zeros.bin': new Uint8Array(5_000_000) });
  assert.ok(file.length < 50_000);
  await assert.rejects(
    openPackage(file, { maxUnpacked: 1_000_000 }),
    /unpacks to more than 1000000/,
  );
  await openPackage(file);
});

test('an entry that unpacks to more than it says is refused', async () => {
  const file = deckWithDirectoryField(slide, 24, 10);
  const pptx = await openPackage(file);
  await assert.rejects(pptx.read(slide), /not what the directory says/);
});

test('an entry with a wrong checksum is refused', async () => {
  const pptx = await openPackage(deckWithDirectoryField('ppt/media/image1.PNG', 16, 1));
  await assert.rejects(pptx.read('ppt/media/image1.PNG'), /not what the directory says/);
});

test('an index that declares entities is refused', async () => {
  const file = deckWith({ '_rels/.rels': '<!DOCTYPE x [<!ENTITY a "aaaa">]><Relationships/>' });
  await assert.rejects(openPackage(file), /Cannot read "_rels\/.rels"/);
});

test('a file that is no zip is refused', async () => {
  await assert.rejects(openPackage(strToU8('not a deck')), /Not a .pptx/);
  await assert.rejects(openPackage(new Uint8Array()), /Not a .pptx/);
  await assert.rejects(openPackage(zipSync({ 'a.txt': strToU8('a') })), /Not a .pptx/);
  await assert.rejects(openPackage(deck().slice(0, -30)), /Not a .pptx/);
});

test('entries written with sizes after the data are read', async () => {
  const { execFileSync } = await import('node:child_process');
  const script = `import io,sys,zipfile
class Pipe(io.RawIOBase):
    def writable(self): return True
    def write(self, data): return sys.stdout.buffer.write(data)
with zipfile.ZipFile(Pipe(), 'w', zipfile.ZIP_DEFLATED) as z:
    z.writestr('[Content_Types].xml', '<Types/>')
    z.writestr('a.xml', 'streamed ' * 99)`;
  const file = new Uint8Array(execFileSync('python3', ['-c', script]));
  const pptx = await openPackage(file);
  assert.equal(await pptx.text('a.xml'), 'streamed '.repeat(99));
  assert.deepEqual(await pptx.save(), file);
  pptx.add('b.xml', 'new', 'application/xml');
  assert.equal(
    strFromU8(/** @type {Uint8Array} */ (unzipSync(await pptx.save())['a.xml'])),
    'streamed '.repeat(99),
  );
});

test('a Buffer, as Node reads files, shares no memory with the parts', async () => {
  const image = 'ppt/media/image1.PNG';
  const file = Buffer.from(deck());
  const pptx = await openPackage(file);
  (await pptx.read(image)).fill(255);
  const content = Buffer.from('<good/>');
  pptx.write('ppt/charts/chart1.xml', content);
  content.fill(0);
  file.fill(0);
  const saved = await pptx.save();
  assert.deepEqual(differences(deck(), saved), ['ppt/charts/chart1.xml']);
  assert.equal(
    strFromU8(/** @type {Uint8Array} */ (unzipSync(saved)['ppt/charts/chart1.xml'])),
    '<good/>',
  );
});

test('indexes too big to read are refused, not left to run out of memory', async () => {
  const file = deckWith({ 'ppt/charts/_rels/chart1.xml.rels': '<a/>'.repeat(5_000_000) });
  assert.ok(file.length < 100_000);
  await assert.rejects(openPackage(file), /lists of links and types pass/);
});

test('entries that share their data are refused', async () => {
  const file = Buffer.from(
    zipSync(
      { ...parts, 'a/outer.bin': new Uint8Array(), 'a/inner.bin': new Uint8Array(900) },
      { level: 0 },
    ),
  );
  await openPackage(file);
  const directory = file.readUInt32LE(file.length - 6);
  const data = file.indexOf('a/outer.bin') + 'a/outer.bin'.length;
  const outer = file.lastIndexOf('a/outer.bin') - 46;
  file.writeUInt32LE(directory - data, outer + 20);
  await assert.rejects(openPackage(file), /share their data/);
});

test('a name that differs between the entry and the directory is refused', async () => {
  const file = Buffer.from(deckWith({ 'ppt/media/image9.PNG': 'x' }));
  file.write('../media/image9.PNG', file.indexOf('ppt/media/image9.PNG'));
  await assert.rejects(openPackage(file), /Broken zip entry/);
});

test('links files typed one by one stay typed one by one', async () => {
  const links = 'application/vnd.openxmlformats-package.relationships+xml';
  const types = strFromU8(parts['[Content_Types].xml'])
    .replace(`<Default Extension="rels" ContentType="${links}"/>`, '')
    .replace(
      '</Types>',
      `<Override PartName="/ppt/slides/_rels/slide1.xml.rels" ContentType="${links}"/></Types>`,
    );
  const pptx = await openPackage(deckWith({ '[Content_Types].xml': types }));
  pptx.remove(slide);
  pptx.link('ppt/charts/chart1.xml', `${office}/image`, { part: 'ppt/media/image1.PNG' });
  const saved = strFromU8(
    /** @type {Uint8Array} */ (unzipSync(await pptx.save())['[Content_Types].xml']),
  );
  assert.ok(!saved.includes('slide1.xml.rels'));
  assert.ok(
    saved.includes(
      `<Override PartName="/ppt/charts/_rels/chart1.xml.rels" ContentType="${links}"/>`,
    ),
  );
});

test('a new part takes nothing from a part that is gone', async () => {
  const types = strFromU8(parts['[Content_Types].xml']).replace(
    '</Types>',
    '<Override PartName="/ppt/slides/slide2.xml" ContentType="old/type"/></Types>',
  );
  const pptx = await openPackage(
    deckWith({
      '[Content_Types].xml': types,
      'ppt/slides/_rels/slide2.xml.rels':
        '<Relationships><Relationship Id="rId1" Type="t" Target="gone.xml"/></Relationships>',
    }),
  );
  pptx.add('ppt/slides/slide2.xml', '<x/>', 'new/type');
  const again = await openPackage(await pptx.save());
  assert.equal(again.contentType('ppt/slides/slide2.xml'), 'new/type');
  assert.deepEqual(again.links('ppt/slides/slide2.xml'), []);
});

test('a name with spaces or accents is found by its address', async () => {
  const sheet = 'ppt/embeddings/Ma Feuille \u00e9.xlsx';
  const address = 'Ma%20Feuille%20%C3%A9.xlsx';
  const pptx = await openPackage(
    deckWith({
      [sheet]: 'x',
      'ppt/charts/_rels/chart1.xml.rels': `<Relationships><Relationship Id="rId1" Type="t" Target="../embeddings/${address}"/></Relationships>`,
      '[Content_Types].xml': strFromU8(parts['[Content_Types].xml']).replace(
        '</Types>',
        `<Override PartName="/ppt/embeddings/${address}" ContentType="sheet"/></Types>`,
      ),
    }),
  );
  assert.equal(pptx.links('ppt/charts/chart1.xml')[0]?.part, sheet);
  assert.equal(pptx.contentType(sheet), 'sheet');
  pptx.remove(sheet);
  pptx.add(sheet, 'new', 'sheet');
  pptx.link(slide, 't', { part: sheet });
  const saved = unzipSync(await pptx.save());
  const text = (/** @type {string} */ name) => strFromU8(/** @type {Uint8Array} */ (saved[name]));
  assert.equal(text('[Content_Types].xml').split(address).length, 2);
  assert.ok(text('ppt/slides/_rels/slide1.xml.rels').includes(`Target="../embeddings/${address}"`));
});

test('names in an old encoding stay apart and stay as they are', async () => {
  const name = 'ppt/media/a_b_c.png';
  const twin = 'ppt/media/a_d_c.png';
  const file = Buffer.from(deckWith({ [name]: '1', [twin]: '2' }));
  for (const [each, byte] of /** @type {const} */ ([
    [name, 0x82],
    [twin, 0x8a],
  ])) {
    for (let at = file.indexOf(each); at >= 0; at = file.indexOf(each, at + 1))
      file[at + 12] = byte;
  }
  const pptx = await openPackage(file);
  assert.equal(pptx.parts().length, 7);
  pptx.write(slide, 'x');
  assert.deepEqual(differences(file, await pptx.save()), [slide]);
});

test('only a part is the target of a link, and only a part can be written', async () => {
  const links = ['#here', '/[Content_Types].xml', '../slides/', '/ppt/slides/_rels/slide1.xml.rels']
    .map((target, i) => `<Relationship Id="rId${i}" Type="t" Target="${target}"/>`)
    .join('');
  const pptx = await openPackage(
    deckWith({
      'ppt/slides/': '',
      'ppt/charts/_rels/chart1.xml.rels': `<Relationships>${links}</Relationships>`,
    }),
  );
  assert.deepEqual(
    pptx.links('ppt/charts/chart1.xml').map(({ part }) => part),
    ['ppt/charts/chart1.xml', undefined, undefined, undefined],
  );
  assert.throws(() => pptx.write('[content_types].xml', ''), /No part/);
});

test('an entity that nobody declared is left as it is', async () => {
  const file = deckWith({
    'ppt/charts/_rels/chart1.xml.rels':
      '<Relationships><Relationship Id="rId1" Type="t" Target="a&constructor;&#x26;&foo;" TargetMode="External"/></Relationships>',
  });
  assert.equal(
    (await openPackage(file)).links('ppt/charts/chart1.xml')[0]?.target,
    'a&constructor;&&foo;',
  );
});

test('a deck zipped again by macOS opens', async () => {
  const name = '__MACOSX/ppt/slides/_rels/._slide1.xml.rels';
  const pptx = await openPackage(
    deckWith({
      [name]: new Uint8Array([0, 5, 22, 7, 255]),
      '__MACOSX/ppt/._presentation.xml': 'x',
    }),
  );
  assert.equal(pptx.parts().length, 5);
  pptx.write(slide, 'x');
  assert.deepEqual(unzipSync(await pptx.save())[name], new Uint8Array([0, 5, 22, 7, 255]));
});

test('a link to a part with odd characters in its name finds it again', async () => {
  for (const name of ['a#1 100%.png', 'a%FF b.png', 'a%20b c.png', '50%.png'].map(
    (file) => `ppt/media/${file}`,
  )) {
    const pptx = await openPackage(deckWith({ [name]: 'x' }));
    pptx.link('ppt/charts/chart1.xml', 't', { part: name });
    const again = await openPackage(await pptx.save());
    assert.equal(again.links('ppt/charts/chart1.xml')[0]?.part, name);
  }
  const pptx = await openPackage(deck());
  pptx.add('ppt/media/a%FF b.png', 'x', 'made/up');
  assert.equal(
    (await openPackage(await pptx.save())).contentType('ppt/media/a%FF b.png'),
    'made/up',
  );
});
