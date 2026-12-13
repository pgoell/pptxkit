import { readFileSync, writeFileSync } from 'node:fs';
import { createDeck, openDeck } from 'pptxkit/node';

/** An agent saves an old copy of a slide's file after a person moved a block on it. */
const [dir, deck] = process.argv.slice(2);
const host = await createDeck(dir, JSON.parse(readFileSync(deck, 'utf8')));
const file = `${dir}/slides/s1.json`;
const old = readFileSync(file, 'utf8');
const box = { x: 500, y: 10, w: 100, h: 50 };
await host.apply({ id: 'drag', actor: 'person', base: 0, onStale: 'refuse', ops: [{ t: 'set', id: 'b1', path: 'box', value: box }] });
writeFileSync(file, old.replace('"Title"', '"Agent"'));
const { refused } = await host.sync();
const { b1 } = (await (await openDeck(dir)).read()).slides.s1.blocks;
const main = JSON.parse(readFileSync(`${dir}/deck.json`, 'utf8')).version;
const { version, blocks } = JSON.parse(readFileSync(file, 'utf8'));
console.log(`${b1.content.paras} at ${b1.box.x}, ${refused.length} refused; file has ${version === main ? 'the version of the deck' : version}, ${blocks.b1.content.paras} at ${blocks.b1.box.x}`);
