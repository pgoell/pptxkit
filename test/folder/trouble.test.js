import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { once } from 'node:events';
import {
  cpSync,
  existsSync,
  mkdirSync,
  readdirSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { openDeck } from 'pptxkit/node';
import { txOf } from '../deck/sample.js';
import { assertFilesMatch, changeIn, edit, json, move, newFolder } from './helpers.js';

/** @typedef {import('pptxkit/node').Host} Host */

/** @param {Host} host @param {string} value @param {number} base */
const retitle = (host, value, base) =>
  host.apply(txOf('ann', base, [{ t: 'set', id: 'b1', path: 'content/paras', value: [value] }]));

/** Moves b3 from s1 to s2 in files read before. @param {string} dir @param {any} s1 @param {any} s2 */
function moveInFiles(dir, s1, s2) {
  s2.blocks.b3 = s1.blocks.b3;
  delete s1.blocks.b3;
  writeFileSync(join(dir, 'slides/s1.json'), JSON.stringify(s1));
  writeFileSync(join(dir, 'slides/s2.json'), JSON.stringify(s2));
}

/** @param {Host} host */
const homesOfB3 = async (host) =>
  Object.entries((await host.read()).slides).flatMap(([id, { blocks }]) =>
    'b3' in blocks ? [id] : [],
  );

test('a block moves between files although someone changed both slides', async () => {
  const { dir, host } = await newFolder();
  const [s1, s2] = [json(dir, 'slides/s1.json'), json(dir, 'slides/s2.json')];
  await retitle(host, 'Ann', 0);
  await host.apply(txOf('ann', 1, [{ t: 'set', id: 's2', path: 'notes', value: ['Ann'] }]));
  moveInFiles(dir, s1, s2);
  assert.deepEqual((await host.sync()).refused, []);
  assert.deepEqual(await homesOfB3(host), ['s2']);
});

test('a block whose new slide is gone stays where it was', async () => {
  const { dir, host } = await newFolder();
  const [s1, s2] = [json(dir, 'slides/s1.json'), json(dir, 'slides/s2.json')];
  await host.apply(txOf('ann', 0, [{ t: 'del', id: 's2' }]));
  moveInFiles(dir, s1, s2);
  const { refused } = await host.sync();
  assert.deepEqual(refused.map(({ op }) => `${op.t} ${op.id}`).sort(), ['add b3', 'del b3']);
  assert.deepEqual(await homesOfB3(host), ['s1']);
  assertFilesMatch(dir, await host.read());
});

test('two edits of one old file land, each judged by what it saw', async () => {
  const { dir, host } = await newFolder();
  const s2 = json(dir, 'slides/s2.json');
  await host.apply(txOf('ann', 0, [{ t: 'set', id: 's2', path: 'notes', value: ['Ann'] }]));
  await retitle(host, 'Ann', 1);
  edit(dir, 'slides/s1.json', (slide) => {
    slide.blocks.b1.content.paras = ['Seen and changed'];
  });
  s2.hidden = true;
  writeFileSync(join(dir, 'slides/s2.json'), JSON.stringify(s2));
  assert.deepEqual((await host.sync()).refused, []);
  const { slides } = await host.read();
  assert.deepEqual(slides.s1?.blocks.b1?.content.paras, ['Seen and changed']);
  assert.deepEqual([slides.s2?.notes, slides.s2?.hidden], [['Ann'], true]);
});

test('a version that the deck never had is reported, now and later', async () => {
  for (const version of [undefined, 1, '1', '0-00000000', '1-00000000', 'x', {}]) {
    const { dir, host } = await newFolder();
    edit(dir, 'slides/s1.json', (slide) => {
      slide.version = version;
      slide.blocks.b3.order = 'q';
    });
    for (const base of [0, 1]) {
      const { problems } = await retitle(host, `Ann ${base}`, base);
      assert.deepEqual(
        problems.map(({ file }) => file),
        ['slides/s1.json'],
        String(version),
      );
    }
    const { blocks } = /** @type {any} */ ((await host.read()).slides.s1);
    assert.deepEqual([blocks.b1.content.paras, blocks.b3.order], [['Ann 1'], 'c']);
    const offered = /use ("[^"]+")/.exec((await host.sync()).problems[0]?.message ?? '')?.[1];
    edit(dir, 'slides/s1.json', (slide) => {
      slide.version = JSON.parse(offered ?? '');
    });
    assert.deepEqual((await host.sync()).problems, []);
    assert.equal((await host.read()).slides.s1?.blocks.b3?.order, 'q');
  }
});

test('the version that a refused edit is offered is the one after the call', async () => {
  const { dir, host } = await newFolder();
  edit(dir, 'slides/s1.json', (slide) => {
    delete slide.version;
    slide.blocks.b1.content.paras = ['Edited'];
  });
  const { problems, version } = await retitle(host, 'Ann', 0);
  assert.equal(version, 1);
  const offered = /use ("[^"]+")/.exec(problems[0]?.message ?? '')?.[1];
  edit(dir, 'slides/s1.json', (slide) => {
    slide.version = JSON.parse(offered ?? '');
  });
  const { refused, problems: left } = await host.sync();
  assert.deepEqual([refused, left], [[], []]);
  assert.deepEqual((await host.read()).slides.s1?.blocks.b1?.content.paras, ['Edited']);
});

test('a folder from git: an edit based on its files merges, one from before is reported', async () => {
  const { dir, host } = await newFolder();
  const before = json(dir, 'slides/s1.json');
  await retitle(host, 'Ann', 0);
  rmSync(join(dir, '.deck'), { recursive: true });
  const twin = `${dir}-twin`;
  cpSync(dir, twin, { recursive: true });

  const clone = await openDeck(dir);
  const s2 = json(dir, 'slides/s2.json');
  await clone.apply(txOf('ann', 1, [{ t: 'set', id: 's2', path: 'notes', value: ['Ann'] }]));
  s2.hidden = true;
  writeFileSync(join(dir, 'slides/s2.json'), JSON.stringify(s2));
  assert.deepEqual((await clone.sync()).refused, []);
  assert.deepEqual(await host.read(), await clone.read());
  assert.deepEqual((await clone.read()).slides.s2?.notes, ['Ann']);

  before.notes = ['Bob'];
  writeFileSync(join(dir, 'slides/s1.json'), JSON.stringify(before));
  assert.deepEqual(
    (await clone.sync()).problems.map(({ file }) => file),
    ['slides/s1.json'],
  );
  assert.deepEqual((await clone.read()).slides.s1?.blocks.b1?.content.paras, ['Ann']);
  await openDeck(dir);

  await openDeck(twin);
  const label = json(twin, 'deck.json').version;
  rmSync(join(twin, '.deck'), { recursive: true });
  await openDeck(twin);
  assert.equal(json(twin, 'deck.json').version, label);
});

test('a slide file deleted while a person changes the slide does not take the change along', async () => {
  const { dir, host } = await newFolder();
  await host.apply(txOf('ann', 0, [{ t: 'set', id: 's3', path: 'notes', value: ['x'] }]));
  const { status, stderr } = changeIn('interrupt.js', dir, {
    AT: 'log.jsonl',
    DELETE: join(dir, 'slides/s2.json'),
  });
  assert.equal(status, 0, stderr);
  assert.deepEqual(
    (await host.sync()).refused.map(({ op, why }) => [op.t, op.id, why]),
    [['del', 's2', 'stale']],
  );
  assert.deepEqual((await host.read()).slides.s2?.notes, ['new']);
  assertFilesMatch(dir, await host.read());
});

test('a file that nobody could read is no base for deleting what came later', async () => {
  const { dir, host } = await newFolder();
  writeFileSync(join(dir, 'slides/s2.json'), '{');
  await host.apply(txOf('ann', 0, [{ t: 'set', id: 's2', path: 'notes', value: ['Ann'] }]));
  rmSync(join(dir, 'slides/s2.json'));
  assert.deepEqual(
    (await host.sync()).refused.map(({ why }) => why),
    ['stale'],
  );
  assert.deepEqual((await host.read()).slides.s2?.notes, ['Ann']);
  assertFilesMatch(dir, await host.read());
});

test('a slide whose file is gone for the moment of a save is not deleted', async () => {
  const { dir, host } = await newFolder();
  const file = join(dir, 'slides/s2.json');
  const slide = json(dir, 'slides/s2.json');
  rmSync(file);
  setTimeout(() => writeFileSync(file, JSON.stringify({ ...slide, notes: ['saved'] })), 30);
  await host.apply(txOf('ann', 0, [{ t: 'set', id: 'deck', path: 'title', value: 'New' }]));
  assert.deepEqual((await host.read()).slides.s2?.notes, ['saved']);
});

test('files that are no text, or no files, are reported and left alone', async () => {
  const { dir, host } = await newFolder();
  const latin1 = Buffer.from(
    readFileSync(join(dir, 'slides/s1.json'), 'utf8').replace('Title', 'café'),
    'latin1',
  );
  writeFileSync(join(dir, 'slides/s1.json'), latin1);
  mkdirSync(join(dir, 'slides/backup.json'));
  const { version, problems } = await host.apply(
    txOf('ann', 0, [{ t: 'set', id: 'deck', path: 'title', value: 'New' }]),
  );
  assert.deepEqual(
    [version, problems.map(({ file }) => file).sort()],
    [1, ['slides/backup.json', 'slides/s1.json']],
  );
  assert.deepEqual(readFileSync(join(dir, 'slides/s1.json')), latin1);
});

test('a newer format stops everything, also when there is a log', async () => {
  const { dir, host } = await newFolder();
  edit(dir, 'deck.json', (deck) => {
    deck.schema = 2;
  });
  const before = readFileSync(join(dir, 'deck.json'), 'utf8');
  await assert.rejects(host.apply(move(0)), /Update pptxkit/);
  await assert.rejects(openDeck(dir), /Update pptxkit/);
  assert.equal(readFileSync(join(dir, 'deck.json'), 'utf8'), before);
  assert.ok(!existsSync(join(dir, '.deck/log.jsonl')));
});

test('changing the deck that read gave changes nothing else', async () => {
  const { dir, host } = await newFolder();
  const deck = /** @type {any} */ (await host.read());
  deck.slides.s1.blocks.b2.content.paras = ['Draft'];
  await host.apply(move(0));
  assert.deepEqual((await host.read()).slides.s1?.blocks.b2?.content.paras, ['Locked']);
  assert.deepEqual(json(dir, 'slides/s1.json').blocks.b2.content.paras, ['Locked']);
});

/** @param {string} dir @param {object | string} owner */
const leaveLock = (dir, owner) =>
  writeFileSync(
    join(dir, '.deck/lock'),
    typeof owner === 'string'
      ? owner
      : JSON.stringify({ thread: 0, id: 'dead', boot: 'an earlier one', ...owner }),
  );

test('the lock of a dead process is taken over, also if its number lives on', async () => {
  const id = '/proc/sys/kernel/random/boot_id';
  const boot = existsSync(id) ? readFileSync(id, 'utf8').trim() : '';
  const gone = spawn(process.execPath, ['-e', '']);
  await once(gone, 'exit');
  for (const owner of [
    '',
    { pid: gone.pid, boot },
    { pid: process.pid, boot },
    { pid: process.ppid, boot: 'an earlier one' },
  ]) {
    const { dir, host } = await newFolder();
    leaveLock(dir, owner);
    const others = await Promise.all(
      Array.from({ length: 8 }, (_, i) =>
        host.apply(txOf(`a${i}`, 0, [{ t: 'set', id: 's2', path: `n${i}`, value: i }])),
      ),
    );
    assert.deepEqual(others.map(({ version }) => version).sort(), [1, 2, 3, 4, 5, 6, 7, 8]);
    assert.deepEqual(readdirSync(join(dir, '.deck')).sort(), ['log.jsonl', 'snapshot.json']);
  }
});

test('a lock that one living process keeps is given up on, one that goes round is not', async () => {
  const { withLock } = await import('../../src/node/files.js');
  const { dir } = await newFolder();
  const lock = join(dir, '.deck/lock');
  const hold = (/** @type {number} */ ms, /** @type {number} */ patience) =>
    withLock(lock, () => new Promise((resolve) => setTimeout(resolve, ms)), patience);
  /** @type {Promise<unknown>} */
  let keeper = Promise.resolve();
  await new Promise((taken) => {
    const work = () => new Promise((resolve) => setTimeout(resolve, 1500, taken(undefined)));
    keeper = withLock(lock, work);
  });
  await assert.rejects(hold(0, 500), /keeps .*lock locked/);
  await keeper;
  await Promise.all(Array.from({ length: 30 }, () => hold(50, 500)));
});

test('many processes that meet a dead lock take turns', { timeout: 60_000 }, async () => {
  const { dir } = await newFolder();
  leaveLock(dir, { pid: 2 ** 22 + 1, boot: 'an earlier one' });
  const script = `import { openDeck } from 'pptxkit/node';
const host = await openDeck(process.argv[1]);
for (let i = 0; i < 10; i++) await host.apply({ id: crypto.randomUUID(), actor: String(process.pid), base: 0, onStale: 'refuse', ops: [{ t: 'set', id: 's2', path: 'n' + process.pid + '-' + i, value: i }] });`;
  const children = Array.from({ length: 6 }, () =>
    spawn(process.execPath, ['--input-type=module', '-e', script, dir], {
      cwd: join(import.meta.dirname, '../..'),
      stdio: 'inherit',
    }),
  );
  const codes = await Promise.all(children.map(async (child) => (await once(child, 'exit'))[0]));
  assert.deepEqual(codes, [0, 0, 0, 0, 0, 0]);
  const deck = await (await openDeck(dir)).read();
  assert.equal(deck.version, 60);
  assert.equal(Object.keys(deck.slides.s2 ?? {}).filter((key) => key.startsWith('n')).length, 60);
});
