import { link, mkdir, open, readdir, readFile, rename, rm, writeFile } from 'node:fs/promises';
import { dirname } from 'node:path';

/** @param {unknown} error */
const codeOf = (error) => /** @type {NodeJS.ErrnoException} */ (error).code;

/**
 * @param {string} path
 * @returns {Promise<string | undefined>} undefined if there is no such file
 */
export async function readText(path) {
  try {
    return await readFile(path, 'utf8');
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
 */
export async function writeText(path, text, draft) {
  await mkdir(dirname(path), { recursive: true });
  await mkdir(dirname(draft), { recursive: true });
  const file = await open(draft, 'w');
  try {
    await file.writeFile(text);
    await file.sync();
  } finally {
    await file.close();
  }
  await rename(draft, path);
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
  const text = await readText(path);
  const file = await open(path, 'a');
  try {
    if (text) await file.truncate(Buffer.byteLength(text.slice(0, text.lastIndexOf('\n') + 1)));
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
  const lines = (await readText(path))?.split('\n').slice(0, -1) ?? [];
  return lines.map((line) => JSON.parse(line));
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

/** @param {number} pid */
function isRunning(pid) {
  try {
    process.kill(pid, 0);
    return true;
  } catch (error) {
    return codeOf(error) === 'EPERM';
  }
}

const PATIENCE = 10_000;

/**
 * Takes away a lock whose process is gone. It is moved aside first and looked at
 * again, because another process may have done the same a moment before.
 *
 * @param {string} path
 * @param {string} aside
 */
async function clearDeadLock(path, aside) {
  try {
    await rename(path, aside);
  } catch (error) {
    if (codeOf(error) === 'ENOENT') return;
    throw error;
  }
  if (isRunning(Number(await readText(aside)))) await link(aside, path);
  await removeFile(aside);
}

/**
 * Runs `work` while nobody else does the same with this lock, in this process or
 * another one. A lock whose process is gone is taken over.
 *
 * @template T
 * @param {string} path
 * @param {() => Promise<T>} work
 * @returns {Promise<T>}
 */
export async function withLock(path, work) {
  await mkdir(dirname(path), { recursive: true });
  const mine = `${path}.${crypto.randomUUID()}`;
  await writeFile(mine, String(process.pid));
  try {
    const start = Date.now();
    for (;;) {
      try {
        await link(mine, path);
        break;
      } catch (error) {
        if (codeOf(error) !== 'EEXIST') throw error;
      }
      const owner = Number((await readText(path)) ?? process.pid);
      if (!isRunning(owner)) await clearDeadLock(path, `${mine}.old`);
      else if (Date.now() - start > PATIENCE)
        throw new Error(`Process ${owner} keeps ${path} locked`);
      else await new Promise((resolve) => setTimeout(resolve, 10));
    }
    try {
      return await work();
    } finally {
      await removeFile(path);
    }
  } finally {
    await removeFile(mine);
  }
}
