import { readFileSync, writeFileSync } from 'node:fs';
import fs from 'node:fs/promises';
import { syncBuiltinESMExports } from 'node:module';

/** Loaded before a script, this edits a slide's file while the script writes its log. */
const file = /** @type {string} */ (process.env.EDIT);
const real = fs.open;
let done = false;
fs.open = (path, ...rest) => {
  if (!done && String(path).endsWith('log.jsonl')) {
    done = true;
    writeFileSync(file, readFileSync(file, 'utf8').replace('"a.png"', '"agent.png"'));
  }
  return real(path, ...rest);
};
syncBuiltinESMExports();
