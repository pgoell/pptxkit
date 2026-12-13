# Edit a PowerPoint file as a deck

A user imports a `.pptx`, changes the deck, and exports it into the original file. Only what differs is written. A copy that somebody edited in PowerPoint comes back as one transaction, and merges with what others did meanwhile.

## Sub-features

- `import`: texts, shapes, pictures, notes, theme, masters and layouts become editable. All else is a `foreign` block, and the report names each.
- `export`: changes, moves, copies, adds and deletes blocks; orders, hides and deletes slides. What cannot be written is left out and named.
- `pull`: matches the shapes of the edited file with those that went out, and gives the edits, the new pictures and a count of what was found.

## How to get to it (user POV)

- `import { importPptx, exportPptx, pull } from 'pptxkit/pptx'`.
- `importPptx(bytes)`, then `apply` from `pptxkit`, then `exportPptx(deck, assets, bytes)`, then `pull(exported, edited)`.

## Driving it with verify

Preconditions: those of [install.md](install.md).

- **The whole trip.** Run `mise run verify`. Three lines start with `import, export and pull`. Each says that three shapes are foreign, that one slide changed, and that the one edited box came back.
- **By hand.** A failed run keeps `talk.pptx`, the made-up talk, and `powerpoint.js`, the script, in `verify-out/work/packed`.
- **Every rule.** `node --test test/pptx/*.test.js`. They are not driven in the installed package.

## Gotchas

- No check here opens PowerPoint. For a change to the export, also validate a changed file against the Office schemas, and have a person open it in PowerPoint.
- `pull` sees what a deck can hold. A colour that was changed inside a chart, or a shadow, is not seen.
