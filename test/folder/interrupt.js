import { readFileSync, rmSync, writeFileSync } from 'node:fs';
import fs from 'node:fs/promises';
import { syncBuiltinESMExports } from 'node:module';

/**
 * Loaded before a script, this edits or deletes a slide's file at the moment
 * the script opens the file named in AT.
 */
const { EDIT = '', DELETE, AT = '' } = process.env;
const real = fs.open;
let done = false;
fs.open = (path, ...rest) => {
  if (!done && String(path).endsWith(AT)) {
    done = true;
    if (DELETE) rmSync(DELETE);
    else writeFileSync(EDIT, readFileSync(EDIT, 'utf8').replace('"a.png"', '"agent.png"'));
  }
  return real(path, ...rest);
};
syncBuiltinESMExports();
