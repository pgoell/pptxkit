import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import {
  appendFileSync,
  cpSync,
  existsSync,
  mkdtempSync,
  readdirSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { after, test } from 'node:test';
import { createDeck, openDeck } from 'pptxkit/node';
import { sample, txOf } from '../deck/sample.js';

const root = mkdtempSync(join(tmpdir(), 'pptxkit-'));
after(() => rmSync(root, { recursive: true }));

let count = 0;
async function newFolder() {
  const dir = join(root, String(++count));
  const deck = sample();
  deck.slides.s3 = { order: 'c', layout: 'l1', blocks: {}, builds: {} };
  return { dir, host: await createDeck(dir, deck) };
}

/** @param {string} dir @param {string} file @returns {any} */
const json = (dir, file) => JSON.parse(readFileSync(join(dir, file), 'utf8'));

/** @param {string} dir @param {string} file @param {(value: any) => void} change */
function edit(dir, file, change) {
  const value = json(dir, file);
  change(value);
  writeFileSync(join(dir, file), JSON.stringify(value, null, 2));
}

/** @param {string} dir */
const bytes = (dir) =>
  Object.fromEntries(
    ['deck.json', ...readdirSync(join(dir, 'slides')).map((name) => `slides/${name}`)].map(
      (file) => [file, readFileSync(join(dir, file), 'utf8')],
    ),
  );

/** The files say exactly what the deck says. @param {string} dir @param {any} deck */
function assertFilesMatch(dir, deck) {
  const { slides, version, ...main } = deck;
  assert.deepEqual(json(dir, 'deck.json'), { version, ...main });
  assert.deepEqual(
    readdirSync(join(dir, 'slides')).sort(),
    Object.keys(slides)
      .map((id) => `${id}.json`)
      .sort(),
  );
  for (const [id, slide] of Object.entries(slides)) {
    const { version: _, ...value } = json(dir, `slides/${id}.json`);
    assert.deepEqual(value, slide);
  }
}

const box = { x: 1, y: 2, w: 3, h: 4 };
const move = (/** @type {number} */ base) =>
  txOf('ann', base, [{ t: 'set', id: 'b1', path: 'box', value: box }]);

test('an agent edits an old copy of a slide while a person moves a block on it', async () => {
  const { dir, host } = await newFolder();
  const old = json(dir, 'slides/s1.json');
  assert.deepEqual((await host.apply(move(0))).refused, []);
  old.blocks.b1.content.paras = ['Agent'];
  writeFileSync(join(dir, 'slides/s1.json'), JSON.stringify(old));
  assert.deepEqual(await host.sync(), { version: 2, refused: [], problems: [] });
  const deck = await host.read();
  assert.deepEqual(deck.slides.s1?.blocks.b1, {
    order: 'a',
    box,
    content: { type: 'text', paras: ['Agent'] },
  });
  assertFilesMatch(dir, deck);
});

test('a clash on one property is refused, named and written down', async () => {
  const { dir, host } = await newFolder();
  const old = json(dir, 'slides/s1.json');
  await host.apply(move(0));
  old.blocks.b1.box.x = 500;
  old.blocks.b3.order = 'q';
  writeFileSync(join(dir, 'slides/s1.json'), JSON.stringify(old));
  const { refused } = await host.sync();
  assert.deepEqual(
    refused.map(({ op, why, by }) => [op.id, why, by]),
    [['b1', 'stale', 'ann']],
  );
  const deck = await host.read();
  assert.deepEqual([deck.slides.s1?.blocks.b1?.box, deck.slides.s1?.blocks.b3?.order], [box, 'q']);
  assertFilesMatch(dir, deck);
  assert.equal(readFileSync(join(dir, '.deck/refused.jsonl'), 'utf8').split('\n').length, 2);
});

test('an edit in a file is not lost when a person changes the slide first', async () => {
  const { dir, host } = await newFolder();
  edit(dir, 'slides/s1.json', (slide) => {
    slide.blocks.b3.order = 'q';
  });
  await host.apply(move(0));
  const deck = await host.read();
  assert.deepEqual([deck.slides.s1?.blocks.b3?.order, deck.slides.s1?.blocks.b1?.box], ['q', box]);
});

test('slides are added, deleted and changed as files, and blocks move between them', async () => {
  const { dir, host } = await newFolder();
  writeFileSync(join(dir, 'slides/s9.json'), '{"order":"z","layout":"l1","blocks":{},"builds":{}}');
  rmSync(join(dir, 'slides/s3.json'));
  const { b1 } = json(dir, 'slides/s1.json').blocks;
  edit(dir, 'slides/s1.json', (slide) => {
    delete slide.blocks.b1;
  });
  edit(dir, 'slides/s2.json', (slide) => {
    slide.blocks.b1 = b1;
  });
  edit(dir, 'deck.json', (deck) => {
    deck.title = 'Renamed';
  });
  assert.deepEqual(await host.sync(), { version: 1, refused: [], problems: [] });
  const deck = await host.read();
  assert.deepEqual(Object.keys(deck.slides).sort(), ['s1', 's2', 's9']);
  assert.deepEqual([deck.title, deck.slides.s2?.blocks.b1], ['Renamed', b1]);
  assert.deepEqual((await host.undo(1, 'ann')).refused, []);
  assertFilesMatch(dir, await host.read());
  assert.ok(existsSync(join(dir, 'slides/s3.json')) && !existsSync(join(dir, 'slides/s9.json')));
});

test('a slide that was added after deck.json was read is not taken for deleted', async () => {
  const { dir, host } = await newFolder();
  const old = readFileSync(join(dir, 'deck.json'));
  const node = { order: 'd', layout: 'l1', blocks: {}, builds: {} };
  await host.apply(txOf('ann', 0, [{ t: 'add', parent: 'deck', in: 'slides', id: 's4', node }]));
  rmSync(join(dir, 'slides/s4.json'));
  writeFileSync(join(dir, 'deck.json'), old);
  assert.ok('s4' in (await host.read()).slides);
});

test('a file edit of a locked block needs its id in unlock', async () => {
  const { dir, host } = await newFolder();
  const change = (/** @type {string[]} */ unlock) =>
    edit(dir, 'slides/s1.json', (slide) => {
      slide.unlock = unlock;
      slide.blocks.b2.order = 'q';
    });
  change([]);
  assert.deepEqual(
    (await host.sync()).refused.map(({ why }) => why),
    ['locked'],
  );
  change(['b2']);
  assert.deepEqual((await host.sync()).refused, []);
  const deck = await host.read();
  assert.equal(deck.slides.s1?.blocks.b2?.order, 'q');
  assertFilesMatch(dir, deck);
});

test('a file that cannot be read is left alone, and the rest goes on', async () => {
  const { dir, host } = await newFolder();
  const file = join(dir, 'slides/s1.json');
  const copy = json(dir, 'slides/s1.json');
  for (const text of [
    '{"order": "a", "blo',
    '{"order":"a"}',
    JSON.stringify({ ...copy, version: 99 }),
    '[]',
    'null',
  ]) {
    writeFileSync(file, text);
    const { refused, problems } = await host.apply(
      txOf('ann', 0, [{ t: 'set', id: 'b1', path: 'order', value: text }]),
    );
    assert.deepEqual([refused, problems.map((problem) => problem.file)], [[], ['slides/s1.json']]);
    assert.equal(readFileSync(file, 'utf8'), text);
  }
  copy.blocks.b3.order = 'fixed';
  writeFileSync(file, JSON.stringify(copy));
  assert.deepEqual((await host.sync()).problems, []);
  const deck = await host.read();
  assert.deepEqual(
    [deck.slides.s1?.blocks.b3?.order, deck.slides.s1?.blocks.b1?.order],
    ['fixed', 'null'],
  );
  assertFilesMatch(dir, deck);
});

test('a copied slide that keeps the old block ids is reported and not deleted', async () => {
  const { dir, host } = await newFolder();
  cpSync(join(dir, 'slides/s1.json'), join(dir, 'slides/s7.json'));
  for (let i = 0; i < 2; i++) {
    const { version, problems } = await host.sync();
    assert.deepEqual([version, problems.map(({ file }) => file)], [0, ['slides/s7.json']]);
    assert.match(problems[0]?.message ?? '', /used twice/);
  }
  assert.ok(existsSync(join(dir, 'slides/s7.json')));
});

test('opening and saving changes no byte, and unknown fields stay', async () => {
  const { dir, host } = await newFolder();
  const before = bytes(dir);
  await (await openDeck(dir)).sync();
  assert.deepEqual(bytes(dir), before);
  await host.apply(move(0));
  const deck = await (await openDeck(dir)).read();
  assert.deepEqual(deck.slides.s1?.fromTheFuture, { kept: [1, null, { deep: true }] });
  assert.equal(json(dir, 'slides/s1.json').blocks.b3.content.unknown, 7);
  assert.equal(bytes(dir)['slides/s2.json'], before['slides/s2.json']);
});

test('a folder without its log, as from git, opens; one from a newer pptxkit does not', async () => {
  const { dir, host } = await newFolder();
  await host.apply(move(0));
  const deck = await host.read();
  rmSync(join(dir, '.deck'), { recursive: true });
  assert.deepEqual(await (await openDeck(dir)).read(), deck);
  rmSync(join(dir, '.deck'), { recursive: true });
  edit(dir, 'deck.json', (main) => {
    main.schema = 2;
  });
  await assert.rejects(openDeck(dir), /format 2/);
  await assert.rejects(openDeck(join(root, 'nothing')), /No deck in/);
  await assert.rejects(createDeck(dir, sample()), /already is a deck|format 2/);
});

test('an edit that is saved while the deck is being written is not written over', async () => {
  const { dir, host } = await newFolder();
  await host.apply(txOf('ann', 0, [{ t: 'set', id: 's3', path: 'notes', value: ['x'] }]));
  const { status, stderr } = spawnSync(
    process.execPath,
    [
      '--import',
      join(import.meta.dirname, 'interrupt.js'),
      join(import.meta.dirname, 'change.js'),
      dir,
    ],
    { env: { ...process.env, EDIT: join(dir, 'slides/s1.json') }, encoding: 'utf8' },
  );
  assert.equal(status, 0, stderr);
  const { blocks } = /** @type {any} */ ((await host.read()).slides.s1);
  assert.deepEqual([blocks.b1.order, blocks.b3.content.asset], ['new', 'agent.png']);
});

test('a file that already says what the deck says is brought to its version', async () => {
  const { dir, host } = await newFolder();
  const old = json(dir, 'slides/s1.json');
  await host.apply(move(0));
  old.blocks.b1.box = box;
  writeFileSync(join(dir, 'slides/s1.json'), JSON.stringify(old));
  await host.sync();
  edit(dir, 'slides/s1.json', (slide) => {
    slide.blocks.b1.box.x = 77;
  });
  assert.deepEqual((await host.sync()).refused, []);
  assert.equal((await host.read()).slides.s1?.blocks.b1?.box?.x, 77);
});

test('a transaction sent twice lands once', async () => {
  const { host } = await newFolder();
  const tx = move(0);
  await host.apply(tx);
  await host.apply(txOf('ann', 1, [{ t: 'set', id: 'b1', path: 'box', value: { ...box, x: 99 } }]));
  assert.deepEqual(await host.apply(tx), { version: 2, refused: [], problems: [] });
  assert.equal((await host.read()).slides.s1?.blocks.b1?.box?.x, 99);
});

test('many changes at once, through two hosts, all land', async () => {
  const { dir, host } = await newFolder();
  const other = await openDeck(dir);
  await Promise.all(
    Array.from({ length: 130 }, (_, i) =>
      (i % 2 ? host : other).apply(
        txOf(`a${i}`, 0, [{ t: 'set', id: 's2', path: `n${i}`, value: i }]),
      ),
    ),
  );
  const deck = await (await openDeck(dir)).read();
  assert.equal(deck.version, 130);
  assert.equal(json(dir, '.deck/snapshot.json').version, 100);
  for (let i = 0; i < 130; i++) assert.equal(deck.slides.s2?.[`n${i}`], i);
  assertFilesMatch(dir, deck);
  assert.deepEqual((await host.undo(1, 'a0')).refused, []);
});

test('a save killed at any point is whole again at the next open', {
  timeout: 120_000,
}, async () => {
  const { dir, host } = await newFolder();
  await host.apply(txOf('ann', 0, [{ t: 'set', id: 's3', path: 'notes', value: ['x'] }]));
  const before = await host.read();
  const seen = { before: 0, after: 0 };
  for (let dieAt = 1; ; dieAt++) {
    const copy = join(root, `die${dieAt}`);
    cpSync(dir, copy, { recursive: true });
    const { status, signal, stderr } = spawnSync(
      process.execPath,
      [
        '--import',
        join(import.meta.dirname, 'die.js'),
        join(import.meta.dirname, 'change.js'),
        copy,
      ],
      { env: { ...process.env, DIE_AT: String(dieAt) }, encoding: 'utf8' },
    );
    assert.ok(signal === 'SIGKILL' || status === 0, stderr);
    const deck = await (await openDeck(copy)).read();
    if (deck.version === 1) assert.deepEqual(deck, before);
    else {
      assert.equal(deck.version, 2);
      assert.deepEqual(Object.keys(deck.slides).sort(), ['s1', 's2', 's4']);
      assert.deepEqual([deck.slides.s1?.blocks.b1?.order, deck.slides.s2?.notes], ['new', ['new']]);
    }
    assertFilesMatch(copy, deck);
    assert.ok(!existsSync(join(copy, '.deck/refused.jsonl')));
    if (status === 0) break;
    seen[deck.version === 1 ? 'before' : 'after']++;
  }
  assert.ok(seen.before > 5 && seen.after > 5, JSON.stringify(seen));
});

test('a last log line that was cut off is dropped, and the log goes on', async () => {
  const { dir, host } = await newFolder();
  await host.apply(move(0));
  appendFileSync(join(dir, '.deck/log.jsonl'), '{"version":2,"tx":{"id":"cué');
  const again = await openDeck(dir);
  assert.equal((await again.read()).version, 1);
  assert.deepEqual(
    (await again.apply(txOf('ann', 1, [{ t: 'set', id: 'b1', path: 'order', value: 'z' }])))
      .refused,
    [],
  );
  assert.equal((await (await openDeck(dir)).read()).slides.s1?.blocks.b1?.order, 'z');
});
