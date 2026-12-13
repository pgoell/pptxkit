import { readFileSync, renameSync } from 'node:fs';
import { link, mkdir, open, readdir, readFile, rename, rm, writeFile } from 'node:fs/promises';
import { dirname } from 'node:path';
import { threadId } from 'node:worker_threads';

/** @param {unknown} error */
const codeOf = (error) => /** @type {NodeJS.ErrnoException} */ (error).code;

/**
 * @param {string} path
 * @returns {Promise<string | undefined>} undefined if there is no such file; throws if it is not UTF-8
 */
export async function readText(path) {
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(await readFile(path));
  } catch (error) {
    if (codeOf(error) === 'ENOENT') return undefined;
    throw error;
  }
}

/**
 * Replaces a file in one step: a reader, or a crash, finds the old or the new one.
 *
 * @param {string} path
 * @param {string} text
 * @param {string} draft where to write it first, on the same disk; a crash can leave it there
 * @param {() => boolean} [isWanted] asked last, right before the file is replaced
 */
export async function writeText(path, text, draft, isWanted = () => true) {
  await mkdir(dirname(path), { recursive: true });
  await mkdir(dirname(draft), { recursive: true });
  const file = await open(draft, 'w');
  try {
    await file.writeFile(text);
    await file.sync();
  } finally {
    await file.close();
  }
  if (isWanted()) renameSync(draft, path);
  else await removeFile(draft);
}

/**
 * Adds a line to a file and waits until it is on the disk. A last line that a
 * crash cut off goes first.
 *
 * @param {string} path
 * @param {unknown} value
 */
export async function appendLine(path, value) {
  await mkdir(dirname(path), { recursive: true });
  const file = await open(path, 'a+');
  try {
    const { size } = await file.stat();
    const { buffer } = await file.read(Buffer.alloc(1), 0, 1, Math.max(0, size - 1));
    if (size > 0 && buffer.toString() !== '\n') {
      await file.truncate((await readFile(path)).lastIndexOf('\n') + 1);
    }
    await file.writeFile(`${JSON.stringify(value)}\n`);
    await file.sync();
  } finally {
    await file.close();
  }
}

/**
 * The lines of a file, without a last one that a crash cut off.
 *
 * @param {string} path
 * @returns {Promise<any[]>}
 */
export async function readLines(path) {
  const bytes = await readFile(path).catch((error) => {
    if (codeOf(error) === 'ENOENT') return Buffer.alloc(0);
    throw error;
  });
  const whole = bytes.subarray(0, bytes.lastIndexOf('\n') + 1);
  return whole
    .toString()
    .split('\n')
    .slice(0, -1)
    .map((line) => JSON.parse(line));
}

/**
 * @param {string} path
 * @param {string} end
 * @returns {Promise<string[]>} the names of the files that end so, without the end
 */
export async function namesIn(path, end) {
  try {
    const names = await readdir(path);
    return names.filter((name) => name.endsWith(end)).map((name) => name.slice(0, -end.length));
  } catch (error) {
    if (codeOf(error) === 'ENOENT') return [];
    throw error;
  }
}

/** @param {string} path */
export const removeFile = (path) => rm(path, { force: true });

/** The locks that this thread holds or waits for. */
const mine = new Set();

/** @typedef {{ pid: number, thread: number, id: string, boot: string }} Owner */

/** Linux gives each start of the machine an id. Elsewhere a lock cannot tell a restart. */
const boot = (() => {
  try {
    return readFileSync('/proc/sys/kernel/random/boot_id', 'utf8').trim();
  } catch {
    return '';
  }
})();

/**
 * @param {string} text
 * @returns {Owner | undefined} undefined for a lock that a power cut left empty
 */
function ownerIn(text) {
  try {
    return JSON.parse(text);
  } catch {
    return undefined;
  }
}

/**
 * Whether the one who made a lock is still there. After a restart another
 * process can have its number, in a container even this one.
 *
 * @param {Owner} owner
 */
function isAlive(owner) {
  const { pid, thread, id } = owner;
  if (owner.boot !== boot) return false;
  if (pid === process.pid && thread === threadId) return mine.has(id);
  try {
    process.kill(pid, 0);
    return true;
  } catch (error) {
    return codeOf(error) === 'EPERM';
  }
}

/**
 * Puts a lock in the place of one whose owner is dead. A second lock, named
 * after the dead one, lets one process at a time try, so that nobody can ever
 * replace a living lock.
 *
 * @param {string} path
 * @param {string} id
 * @param {string} found what the dead lock says
 * @param {number} patience
 * @returns {Promise<boolean>} false if somebody else was faster
 */
async function replaceDead(path, id, found, patience) {
  const claim = `${path}.${ownerIn(found)?.id ?? 'empty'}.dead`;
  await take(claim, id, patience);
  try {
    if ((await readText(path)) !== found) return false;
    await rename(await writeCard(path, id), path);
    return true;
  } finally {
    await removeFile(claim).catch(() => {});
  }
}

/**
 * @param {string} path
 * @param {string} id
 */
async function writeCard(path, id) {
  const card = `${path}.${id}`;
  await writeFile(card, JSON.stringify({ pid: process.pid, thread: threadId, id, boot }));
  return card;
}

/**
 * @param {string} path
 * @param {string} id
 * @returns {Promise<boolean>} false if the lock is there already
 */
async function tryTake(path, id) {
  const card = await writeCard(path, id);
  try {
    await link(card, path);
    return true;
  } catch (error) {
    if (codeOf(error) === 'EEXIST') return false;
    throw error;
  } finally {
    await removeFile(card).catch(() => {});
  }
}

/**
 * Takes a lock, and waits while others have it. It gives up only if one of them
 * keeps it for too long, not if there are many.
 *
 * @param {string} path
 * @param {string} id
 * @param {number} patience
 * @returns {Promise<void>}
 */
async function take(path, id, patience) {
  let last = '';
  let since = 0;
  while (!(await tryTake(path, id))) {
    const found = await readText(path);
    if (found === undefined) continue;
    const owner = ownerIn(found);
    if (!owner || !isAlive(owner)) {
      if (await replaceDead(path, id, found, patience)) return;
      continue;
    }
    if (found !== last) [last, since] = [found, Date.now()];
    if (Date.now() - since > patience) throw new Error(`Process ${owner.pid} keeps ${path} locked`);
    await new Promise((resolve) => setTimeout(resolve, 10));
  }
}

/**
 * Runs `work` while nobody else does the same with this lock, in this process or
 * another one on this machine.
 *
 * @template T
 * @param {string} path
 * @param {() => Promise<T>} work
 * @param {number} [patience] how many milliseconds one other may keep it
 * @returns {Promise<T>}
 */
export async function withLock(path, work, patience = 10_000) {
  await mkdir(dirname(path), { recursive: true });
  const id = crypto.randomUUID();
  mine.add(id);
  try {
    await take(path, id, patience);
    try {
      return await work();
    } finally {
      await removeFile(path);
    }
  } finally {
    mine.delete(id);
  }
}
