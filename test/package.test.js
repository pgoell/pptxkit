import assert from 'node:assert/strict';
import { test } from 'node:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { openPackage } from 'pptxkit/pptx';
import { deck, parts } from './deck.js';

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
  pptx.add('b.xml', 'new', 'application/xml');
  assert.equal(
    strFromU8(/** @type {Uint8Array} */ (unzipSync(await pptx.save())['a.xml'])),
    'streamed '.repeat(99),
  );
});
