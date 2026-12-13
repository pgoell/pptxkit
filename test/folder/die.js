import sync from 'node:fs';
import fs from 'node:fs/promises';
import { syncBuiltinESMExports } from 'node:module';

/** Loaded before a script, this kills the process just before its nth file operation. */
let left = Number(process.env.DIE_AT);

/** @param {any} object @param {string[]} names */
function count(object, names) {
  for (const name of names) {
    const real = object[name].bind(object);
    object[name] = (/** @type {any[]} */ ...args) => {
      if (--left === 0) process.kill(process.pid, 'SIGKILL');
      return real(...args);
    };
  }
}
count(sync, ['renameSync']);
count(fs, ['open', 'rename', 'rm', 'link', 'writeFile', 'mkdir']);
const { open } = fs;
fs.open = async (...args) => {
  const file = await open(...args);
  count(file, ['writeFile', 'sync', 'truncate', 'close']);
  return file;
};
syncBuiltinESMExports();
