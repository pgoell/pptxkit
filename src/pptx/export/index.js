import { child, declared, walk } from '../../xml/index.js';
import { kindOf, linkId, linkIdsOf, own } from '../ooxml.js';
import { inOrder, unmoved } from '../order.js';
import { hashOf, readPresentation, readXml } from '../read.js';
import { identify, shapesIn } from '../shape/index.js';
import { writeFrame } from './frame.js';
import { Job } from './job.js';
import { writeSlide } from './slide.js';

/**
 * @typedef {import('../../xml/index.js').Xml} Xml
 * @typedef {import('../../xml/index.js').Element} Element
 * @typedef {import('../../deck/model.js').Deck} Deck
 * @typedef {import('../read.js').Assets} Assets
 * @typedef {import('../read.js').Loss} Loss
 * @typedef {import('../../package/index.js').Package} Package
 *
 * @typedef {object} Placed where a slide or a block went
 * @property {string} order its place in the deck
 * @property {string} part
 * @property {number} [shape] for a block: the id of its shape, and how many before it have the same
 * @property {number} [nth]
 * @property {string} [src] the imported block that it is, or is a copy of
 *
 * @typedef {object} Exported an exported file, with what `pull` needs to read it back
 * @property {Uint8Array} file
 * @property {string} deck the deck's id
 * @property {number} version the deck's version
 * @property {Record<string, Placed>} map by the id of a slide or block
 * @property {Loss[]} report what the file lacks
 */

/**
 * The slides that a part links to, also from its notes.
 *
 * @param {Package} pptx
 * @param {string} part
 */
function slidesFrom(pptx, part) {
  const partsOf = (/** @type {string} */ from, /** @type {string} */ kind) =>
    pptx.links(from).flatMap((link) => (link.part && kindOf(link) === kind ? [link.part] : []));
  return [part, ...partsOf(part, 'notesSlide')].flatMap((from) => partsOf(from, 'slide'));
}

/**
 * The slides that the deck has deleted and that must stay all the same: a link
 * to one that is gone would lead nowhere, and PowerPoint then repairs the file.
 *
 * @param {Job} job
 * @param {Map<string, string>} links the link from the main part to each slide
 * @returns {Promise<Map<string, string>>} what holds each of them
 */
async function heldSlides({ pptx, origin, deck }, links) {
  /** @type {Map<string, string>} */
  const held = new Map();
  const ids = new Map([...origin.parts].map(([id, { part }]) => [part, id]));
  const { root } = await readXml(pptx, origin.main);
  const list = child(root, 'sldIdLst');
  const named = new Set(
    [...walk(root)].flatMap((each) =>
      each.parent === list ? [] : linkIdsOf(each).map(({ id }) => id),
    ),
  );
  for (const [id, link] of links)
    if (!Object.hasOwn(deck.slides, id) && named.has(link)) held.set(id, 'A custom show');

  const stays = [...origin.parts.keys()].filter(
    (id) => !links.has(id) || Object.hasOwn(deck.slides, id) || held.has(id),
  );
  for (const from of stays) {
    for (const part of slidesFrom(pptx, origin.parts.get(from)?.part ?? '')) {
      const id = ids.get(part);
      if (!id || id === from || Object.hasOwn(deck.slides, id) || held.has(id)) continue;
      held.set(id, 'A slide');
      stays.push(id);
    }
  }
  return held;
}

/**
 * Sorts the slides into the file's sections. A moved slide joins the section of
 * the one before it.
 *
 * @param {Xml} xml
 * @param {{ number: string, rank: number, isKept: boolean }[]} slides in their new order, also those that go: `rank` is the place that each had
 */
function arrangeSections(xml, slides) {
  const lists = [...walk(child(xml.root, 'extLst'))].filter(
    ({ local, parent }) => local === 'sldIdLst' && parent?.local === 'section',
  );
  if (lists.length === 0) return;
  const stays = unmoved(
    slides.map(({ rank }) => rank),
    slides.map(({ isKept }) => (isKept ? slides.length : 1)),
  );
  const entries = new Map(
    lists.flatMap((list, section) =>
      list.children.map((each) => [each.attributes.id ?? '', { section, each }]),
    ),
  );
  const texts = lists.map(() => '');
  let section = 0;
  for (const [i, { number, isKept }] of slides.entries()) {
    const entry = entries.get(number);
    if (!entry) continue;
    if (stays.has(i)) section = Math.max(section, entry.section);
    const there = /** @type {Element} */ (lists[section]).scope;
    if (isKept) texts[section] += declared(xml.slice(entry.each), entry.each.scope, there);
  }
  xml.splice(
    lists.map((list, i) => {
      const { prefix, local, start, end } = list;
      const tag = xml.tag(list, {}).replace(/\s*\/>$/, '>');
      return { start, end, by: `${tag}${texts[i]}</${prefix}${local}>` };
    }),
  );
}

/**
 * Takes out the slides that the deck has no more.
 *
 * @param {Job} job
 * @param {string[]} ids the slides of the file
 * @param {Element[]} items the entries for them in the file's list
 * @returns {Promise<string[]>} the slides that stay
 */
async function dropSlides(job, ids, items) {
  const { origin, deck, pptx } = job;
  const links = new Map(ids.map((id, i) => [id, linkId(items[i], 'id') ?? '']));
  const held = await heldSlides(job, links);
  for (const [id, holder] of held) {
    const why = `${holder} links to it, so it is still there.`;
    job.lose({ what: 'deleted slide', slide: id }, why);
  }
  const kept = ids.filter((id) => Object.hasOwn(deck.slides, id) || held.has(id));
  for (const id of ids) if (!kept.includes(id)) pptx.unlink(origin.main, links.get(id) ?? '');
  return kept;
}

/**
 * Brings the slides into the deck's order.
 *
 * @param {Job} job
 */
async function arrangeSlides(job) {
  const { origin, deck } = job;
  const before = Object.keys(origin.deck.slides);
  const xml = await job.main();
  const items = child(xml.root, 'sldIdLst')?.children ?? [];
  const kept = await dropSlides(job, before, items);
  const slides = { ...origin.deck.slides, ...deck.slides };
  const all = inOrder(slides).flatMap(([id]) => {
    const rank = before.indexOf(id);
    const number = items[rank]?.attributes.id ?? '';
    return rank < 0 ? [] : [{ id, rank, number, isKept: kept.includes(id) }];
  });
  const stays = all.filter(({ isKept }) => isKept);
  const [first, last] = [items[0], items.at(-1)];
  if (!first || !last || stays.map(({ id }) => id).join() === before.join()) return;
  const texts = stays.map(({ rank }) => xml.slice(/** @type {Element} */ (items[rank])));
  xml.replace({ start: first.start, end: last.end }, texts.join(''));
  arrangeSections(xml, all);
}

/**
 * All parts that the file can reach from its start.
 *
 * @param {Package} pptx
 */
function reachable(pptx) {
  const found = new Set(['']);
  for (const part of found)
    for (const link of pptx.links(part)) if (link.part) found.add(link.part);
  return found;
}

/**
 * Where the blocks of a slide are in the file that goes out.
 *
 * @param {Job} job
 * @param {string} slide
 * @param {string[]} blocks back to front
 */
async function placesOn({ deck, origin, pptx }, slide, blocks) {
  const part = origin.parts.get(slide)?.part ?? '';
  const shapes = shapesIn(await readXml(pptx, part)).map((shape) => identify(shape).shape);
  const nodes = deck.slides[slide]?.blocks ?? {};
  return blocks.map((id, i) => {
    const shape = /** @type {number} */ (shapes[i]);
    const nth = shapes.slice(0, i).filter((each) => each === shape).length;
    const { order, src } = own(nodes, id) ?? { order: '', src: id };
    const place = { order, part, shape, nth, ...(typeof src === 'string' && { src }) };
    return /** @type {[string, Placed]} */ ([id, place]);
  });
}

/**
 * Writes a deck into the PowerPoint file it came from. Only what differs from
 * that file is written, so all else goes out as it came in. What cannot be
 * written is left out and named in the report.
 *
 * @param {Deck} deck
 * @param {Assets} assets the pictures that were added; those of the original need not be here
 * @param {Uint8Array} file the file that the deck was imported from
 * @returns {Promise<Exported>}
 */
export async function exportPptx(deck, assets, file) {
  const original = new Uint8Array(file);
  if (deck.origin?.sha256 !== (await hashOf(original)))
    throw new Error('This is not the file that the deck was imported from');
  const origin = await readPresentation(original);
  const job = new Job(origin, deck, assets);
  const before = reachable(origin.pptx);
  /** @type {[string, Placed][]} */
  const map = [];
  for (const [id, { order }] of inOrder(deck.slides)) {
    const part = origin.parts.get(id)?.part;
    if (!part || !Object.hasOwn(origin.deck.slides, id)) job.lose({ what: 'slide', slide: id });
    else map.push([id, { order, part }], ...(await placesOn(job, id, await writeSlide(job, id))));
  }
  await writeFrame(job);
  await arrangeSlides(job);
  await job.finish();
  const after = reachable(origin.pptx);
  for (const part of before) if (part && !after.has(part)) origin.pptx.remove(part);
  return {
    file: await origin.pptx.save(),
    deck: deck.id,
    version: deck.version,
    map: Object.fromEntries(map),
    report: job.report,
  };
}
