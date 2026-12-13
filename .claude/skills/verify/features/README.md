# pptxkit verification map

The list of what a user can do with the package, and how to prove each. Read it before you verify a change, then follow the feature's file. A pull request that adds a feature adds its file here and its flow to `../run`.

## Before every recipe

- Run from the root of the checkout, after `mise run install`.
- Use the installed package in `verify-out/work/packed/`, never `src/` directly.
- Use made-up decks only.

## Each feature file

One paragraph on what the user sees, then four sections: `Sub-features`, `How to get to it (user POV)`, `Driving it with verify` and `Gotchas`. Say which proof needs PowerPoint.

## Features

- [Install and import](install.md): the package installs from a tarball and from git, and loads in Node and in a browser.
- [Open and save a .pptx](round-trip.md): the parts of a file can be read, changed and saved, and the rest keeps its bytes.
- [Change a deck together](deck.md): two writers on one deck, in memory or as a folder of files, with refusals and undo.
- [Edit a PowerPoint file as a deck](powerpoint.md): import, change, export into the original, and take back what was edited in PowerPoint.
