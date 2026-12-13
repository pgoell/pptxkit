import fs from 'node:fs/promises';
import { syncBuiltinESMExports } from 'node:module';

/** Loaded before a script, this kills the process just before its nth file operation. */
let left = Number(process.env.DIE_AT);
for (const name of /** @type {const} */ (['open', 'rename', 'rm', 'link', 'writeFile', 'mkdir'])) {
  const real = /** @type {any} */ (fs[name]);
  /** @type {any} */ (fs)[name] = (/** @type {any[]} */ ...args) => {
    if (--left === 0) process.kill(process.pid, 'SIGKILL');
    return real(...args);
  };
}
syncBuiltinESMExports();
