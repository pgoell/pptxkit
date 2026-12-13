# Open and save a .pptx

A user opens a PowerPoint file as its parts, changes some and saves it. Every part they left alone comes out with the bytes it came in with. The library knows nothing about slides at this level.

## Sub-features

- `read`: list the parts, read one as text or bytes, see its content type and its links.
- `change`: replace, add or remove a part, and link or unlink two parts.
- `save`: only changed parts are packed again. A file nobody changed is saved as it was.
- `refuse`: an entry name that points outside its folder, a file that unpacks past the limit, an index that declares entities.

## How to get to it (user POV)

- `import { openPackage } from 'pptxkit/pptx'`, then `const pptx = await openPackage(bytes)`.
- `pptx.write(name, (await pptx.text(name)).replace(...))`, then `await pptx.save()`.

## Driving it with verify

Preconditions: those of [install.md](install.md).

- **The whole trip.** Run `mise run verify`. Three lines start with `round trip`, for Node 22, Node 24 and Chromium. Each says that one slide changed of 5 parts.
- **By hand.** A failed run keeps the project. `cd verify-out/work/packed` has `deck.pptx`, the made-up deck, and `round-trip.js`, the script that ran.
- **Refusals.** `node --test test/package.test.js` covers them. They are not driven in the installed package.

## Gotchas

- The made-up deck in `test/pptx/made-up/parts.js` holds what a careless rewrite loses. It is not a deck that PowerPoint would open.
- Whether PowerPoint opens a saved file without a repair prompt is not shown here. A person checks that with real decks in pgoell/pptxkit#12.
- The round trip compares with the library's own reader. The tests compare with another zip library.
