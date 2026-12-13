# pptxkit: project instructions

Read, draw, edit and write slide decks in JavaScript, with native PowerPoint in and out.

## Layout

[The design](https://github.com/pgoell/decks/blob/master/docs/engine-design.md) holds the data model, the API and the order of work. Read it before you add a module.

- `src/`: plain JavaScript with JSDoc types, entry point `src/index.js`. No build step: npm and the git URL ship `src/` as it is.
- `src/deck/`: the deck, and the one way to change it: `apply`. `diff`, `undo` and the rules for conflicts and locks live here.
- `src/node/`: a deck as a folder, public as `pptxkit/node`. `.deck/` holds the truth, a snapshot and a log. `deck.json` and `slides/` are copies that people and agents may edit.
- `src/pptx/`: a `.pptx` as a deck, public as `pptxkit/pptx`. `read.js` turns a file into a deck, and gives the same ids each time. The export reads the original again and splices in only what differs. `pull` reads both files and runs `diff`. `shape/` holds how to read and how to write each property, side by side.
- `src/package/`: a `.pptx` as its parts, types and links. It copies untouched parts through as they are, and it knows nothing about slides.
- `src/xml/`: XML as text with the place of each element, changed by splicing. Never write a part out from a tree: PowerPoint files hold what we do not know.
- `test/`: `node --test`
- `src/node/`, and `src/chromium/` once it exists, are the only folders that may import Node's built-ins. All other code also runs in a browser; `biome.json` enforces it.

## Commands

mise owns every command. `mise tasks` lists them.

```sh
mise run test           # node --test on Node 22 and 24
mise run lint           # biome check, tsc on the JSDoc types
mise run fmt            # biome format
mise run verify         # the packed package in Node and in Chromium
mise run check-commits  # cocogitto on unpushed commits
```

## Structure

- Build deep modules: a small interface over much hidden work. No pass-through wrappers, barrel files or `utils` grab bags.
- A module exports its public names from one entry file. Other modules import those names and reach no deeper.
- At most about 7 entries per folder; above that, group by concept into a subfolder with one entry point. `scripts/check-fan-out` enforces it, with `.fan-out-baseline` for accepted overages and `.fan-out-excludes` for folders that are lists by design.
- No file passes 5000 tokens (bytes/4); `scripts/check-file-size` enforces it. A Claude Code hook in `.claude/settings.json` runs both checks on each edit.

## Comments and pull requests

- Names and structure explain the code. A comment says only what the code cannot: a limit from outside it (a spec, a hardware or library quirk) or a reason that would surprise a reader. No comment restates the code, narrates the change or tells its history.
- `scripts/check-comments` fails on a comment a change adds, on commit, push and in CI. It lets through license headers, tool directives (`noqa`, `biome-ignore`, `NOLINT` ...), doc comments (`/**`, `///`, `//!`), a Rust `SAFETY:` comment and a comment that links the spec, issue or vendor doc it follows. Turn a "do not change" comment into a type, lint rule or test instead. Generated or vendored code goes in `.comments-excludes`. In Claude Code, `/pstack:no-comments` (the pstack plugin) reviews a diff by the same rule.
- The pull request explains the change. Under "Changes" in its body, show each change that needs explaining as a short excerpt of the code, say why it looks that way, and link the docs, spec or issue it follows.

## Conventions

- Conventional Commits (`feat:`, `fix:`, `chore:` ...). The `commit-msg` hook rejects anything else.
- Default branch is `main`. With branch protection applied (`mise run repo:apply-settings`), changes land through PRs that pass Lint, Test, Commits, Review and Security.
- Before a commit that changes behaviour, run the `verify` skill (`.claude/skills/verify/SKILL.md`) and put what it shows under Testing in the pull request.
- `.claude/settings.json` turns on the pstack plugin. For a change that needs rigour, start the task with `/pstack:poteto-mode`. Before you open a pull request that changes behaviour, review the diff with pstack's `interrogate`: only a person can type `/pstack:interrogate`, so an agent reads `skills/interrogate/SKILL.md` in the installed plugin and follows it. Its reviewers are the `interrogate reviewers` line of `~/.claude/rules/pstack-models.md`; name under Testing each one that answered and each that did not.
- An issue says what shows it is finished under "Done when" (`.github/ISSUE_TEMPLATE/task.md`), also when you open it with `gh`. A pull request's body shows the command and output that prove it, says what no check covers, and lists what the change decided that the issue did not.
- Review and Security are Claude reviews in CI. They follow `REVIEW.md`; answer every Important thread before the merge. A PR that touches a path in `.github/CODEOWNERS` also needs a code owner's review.
- Every `uses:` in a workflow names a full commit SHA, with the version as a comment. The repo refuses an action on a tag, and any action whose owner is not in `.github/selected-actions.json`. Dependabot updates the SHAs.
- Update from the Copier template with `uvx copier update`. The template is for TypeScript on bun. Keep this repo's npm, `node --test`, `tsconfig.json`, `biome.json` and `README.md`.
- The repo is public. Tests and fixtures use made-up decks only. Never commit a real deck, a slide or text from one, or a client template.
