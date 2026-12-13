import sync from 'node:fs';
import fs from 'node:fs/promises';
import { syncBuiltinESMExports } from 'node:module';
import { basename } from 'node:path';

/** Loaded before a script, this kills the process just before its nth file operation. */
let left = Number(process.env.DIE_AT);

/** @param {any} object @param {string[]} names @param {string} [of] the file it belongs to */
function count(object, names, of = '') {
  for (const name of names) {
    const real = object[name].bind(object);
    object[name] = (/** @type {any[]} */ ...args) => {
      if (--left === 0) {
        sync.writeSync(2, `stopped before ${of}${name}`);
        process.kill(process.pid, 'SIGKILL');
      }
      return real(...args);
    };
  }
}
count(sync, ['renameSync']);
count(fs, ['open', 'rename', 'rm', 'link', 'writeFile', 'mkdir']);
const { open } = fs;
fs.open = async (...args) => {
  const file = await open(...args);
  count(file, ['writeFile', 'sync', 'truncate', 'close'], `${basename(String(args[0]))} `);
  return file;
};
syncBuiltinESMExports();
