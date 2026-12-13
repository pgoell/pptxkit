# pptxkit

Read, draw, edit and write slide decks in JavaScript, with native PowerPoint in and out. Plain JavaScript, no build step, no Python.

A person and an agent change the same deck. A deck is a folder of JSON files. An imported `.pptx` stays beside them, and the export patches it, so what pptxkit does not understand goes back out as it came in. [The design](https://github.com/pgoell/decks/blob/master/docs/engine-design.md) says why, and lists the order of work.

Work in progress. A PowerPoint file can be edited as a deck. The export writes the changes into the original, and whatever nobody changed keeps its bytes:

```js
import { apply } from 'pptxkit';
import { exportPptx, importPptx, pull } from 'pptxkit/pptx';

const { deck, assets, report } = await importPptx(original); // report: what can only be moved, such as SmartArt
const [slide] = Object.values(deck.slides);
const [title] = Object.keys(slide.blocks);
const next = apply(deck, {
  id: crypto.randomUUID(),
  actor: 'ann',
  base: deck.version,
  onStale: 'refuse',
  ops: [{ t: 'set', id: title, path: 'content/paras', value: [{ runs: [{ text: 'Final' }] }] }],
});
const exported = await exportPptx(next.deck, assets, original);
// exported.file: the .pptx. exported.report: what could not be written.

const { tx } = await pull(exported, editedInPowerPoint); // apply it like any other transaction
```

Lengths and text sizes are in px on a slide of 1920 x 1080, so 2 px are 1 pt. A colour is `#1f3864`, `accent1`, or a theme colour with a change such as `accent1+lumMod:75000`.

Nobody has opened an export in PowerPoint yet ([#12](https://github.com/pgoell/pptxkit/issues/12)). New slides, tables and charts cannot be written yet. `pull` sees only what a deck can hold: a shadow that was added in PowerPoint stays in that file.

`openPackage` from `pptxkit/pptx` gives the parts of a file, for anything else.

A deck can be changed by several writers at once. As a folder, it is JSON that an agent edits like any other file:

```js
import { openDeck } from 'pptxkit/node';

const deck = await openDeck('my-talk');
const { version } = await deck.read();
await deck.apply({
  id: crypto.randomUUID(),
  actor: 'ann',
  base: version,
  onStale: 'refuse',
  ops: [{ t: 'set', id: 'title', path: 'box', value: { x: 96, y: 80, w: 800, h: 120 } }],
});
const { refused } = await deck.sync(); // takes in what was edited in the files
```

## Install

From npm (from the first release on):

```sh
npm install pptxkit
```

From GitHub, at a tag or a branch:

```sh
npm install github:pgoell/pptxkit#v0.1.0
```

Both give the same files. Node 22 or later.

## Develop

Needs [mise](https://mise.jdx.dev), and Chrome or Chromium for `verify`.

```sh
mise install      # node 22 and 24, lefthook, cocogitto, jq
mise run install  # git hooks + dependencies
mise run test     # node --test on both Nodes
mise run lint     # biome + tsc on the JSDoc types
mise run verify   # install the packed package, use it in Node and in Chromium
```

The Claude Code hook in `.claude/settings.json` needs `jq` on `PATH` or in mise's global config (`mise use -g jq`): it reads no project's mise config, so the `jq` above does not serve it.

`.claude/settings.json` also turns on [pstack](https://github.com/cursor/plugins/tree/main/pstack), a Claude Code plugin for planning, reviewing and proving changes. The settings pin it to a commit, because a plugin can run commands on your machine; read what changed before you move the pin. Once per machine, run `claude plugin marketplace add "cursor/plugins#$(jq -r '.extraKnownMarketplaces["cursor-plugins"].source.ref' .claude/settings.json)"` and, in this repo, `claude plugin install pstack@cursor-plugins --scope project`. Then run `/pstack:setup-pstack` in a session: it writes which model takes which role to `~/.claude/rules/pstack-models.md`, outside the repo.

Commit messages follow [Conventional Commits](https://www.conventionalcommits.org); the `commit-msg` hook checks them with cocogitto.

## Release

Set `version` in `package.json`, merge, then push a matching tag such as `v0.1.0`. The Publish workflow sends the tag to npm once the repo has an `NPM_TOKEN` secret; without it the workflow skips the publish and the tag installs from GitHub only.

## Licence

MIT, see [LICENSE](LICENSE).
