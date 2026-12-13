# Change a deck together

A person and an agent change one deck at once. Changes to different properties both land. A change to a property that someone else has changed since is refused and named. The deck is an object in memory, or a folder of JSON files that an agent edits like any other file.

## Sub-features

- `apply`: one transaction on a deck, with refusals for `stale`, `locked`, `gone` and `invalid`.
- `diff`: the operations between two states of a deck.
- `undo`: the transaction that takes back an earlier one and leaves later edits alone.
- `folder`: `createDeck` and `openDeck` keep `deck.json`, `slides/<id>.json` and the log in `.deck/`. `sync` takes in edited files.

## How to get to it (user POV)

- `import { apply, diff, parseDeck, undo } from 'pptxkit'`, in Node or a page.
- `import { createDeck, openDeck } from 'pptxkit/node'`, in Node. Then `host.read()`, `host.apply(tx)`, `host.undo(version, actor)` and `host.sync()`.
- Or edit `slides/<id>.json` by hand. Keep its `version` as it is: it says which state the edit started from, and a version the deck never had is reported. To change a locked block, add `"unlock": ["<block id>"]` to the file.

## Driving it with verify

Preconditions: those of [install.md](install.md).

- **In memory.** Run `mise run verify`. Three lines start with `two writers`, for Node 22, Node 24 and Chromium.
- **In a folder.** Two lines start with `folder`, for Node 22 and 24. Each shows the agent's text and the person's place, in the deck and in the file.
- **By hand.** A failed run keeps `verify-out/work/packed`, with the decks in `folder-22/` and `folder-24/`.

## Gotchas

- A copied slide file needs new ids for its blocks. `sync` lists it under `problems` until it has them, and leaves the file alone.
- Read a slide's file again after a `sync`. Saving twice from one old copy is refused where the two saves differ, because it looks the same as two agents with one old copy each.
- A slide's file that is gone for 100 ms counts as deleted. `undo` brings the slide back.
- A save in the instant in which the library replaces that same file can still be lost: no file system call closes that gap. It lasts for one read and one rename.
- `.deck/` is the history. A folder without it, as from git, opens as it is and starts a new one, and then an older copy of a slide is reported instead of merged.
- What `sync` refuses from a file is also written to `.deck/refused.jsonl`, because the file itself then shows the deck again.
- Two processes may use one folder. Each change holds `.deck/lock` while it runs.
