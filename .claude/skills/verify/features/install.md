# Install and import

A user adds pptxkit to a project, from npm or from the git URL, and imports it in Node or in a page with no build step.

## Sub-features

- `install-packed`: the files that npm would publish are enough to import the package.
- `install-git`: an install from the git URL gives a working package.
- `import-node`: the import works on Node 22 and Node 24.
- `import-browser`: the same files load in Chromium as plain modules.

## How to get to it (user POV)

- Run `npm install pptxkit`, or `npm install github:pgoell/pptxkit#<tag>`.
- Write `import { version } from 'pptxkit'` in a module, or map `pptxkit` in a page's import map.

## Driving it with verify

Preconditions: a clean `npm pack --dry-run`, and Chrome or Chromium on `PATH`.

- **All four.** Run `mise run verify`. The report has one `ok` line for packing and installing, and four more with `install` in their name that each end in the version from `package.json`.
- **Look at a failure.** A failed run keeps the installed project. Run `cd verify-out/work/packed && node --input-type=module -e "import * as kit from 'pptxkit'; console.log(kit)"` there.

## Gotchas

- The git install takes the last commit, not your uncommitted changes. Commit first when your change touches `package.json` or `src/`.
- A Node built-in anywhere in the browser code fails only the Chromium line, with `Failed to fetch dynamically imported module`.
- npm itself is not driven: nothing is published yet.
