import { child, walk } from '../../xml/index.js';
import { kindOf, linkId, linkIdsOf } from '../ooxml.js';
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
 *
 * @typedef {object} Exported an exported file, with what `pull` needs to read it back
 * @property {Uint8Array} file
 * @property {string} deck the deck's id
 * @property {number} version the deck's version
 * @property {Record<string, Placed>} map by the id of a slide or block
 * @property {Loss[]} report what the file lacks
 */

/**
 * Whether a slide can go. A link to it would lead nowhere, and PowerPoint then
 * repairs the file.
 *
 * @param {Job} job
 * @param {string} id
 * @param {string} link the link from the main part
 */
async function holderOf(job, id, link) {
  const { pptx, origin, deck } = job;
  const part = origin.parts.get(id)?.part;
  for (const [other, { part: from }] of origin.parts) {
    const leads = pptx.links(from).some((each) => kindOf(each) === 'slide' && each.part === part);
    if (other !== id && (deck.slides[other] || !origin.deck.slides[other]) && leads)
      return 'A slide';
  }
  const { root } = await job.main();
  const list = child(root, 'sldIdLst');
  const isNamed = [...walk(root)].some(
    (each) => each.parent !== list && linkIdsOf(each).some((used) => used.id === link),
  );
  return isNamed && 'A custom show';
}

/**
 * Sorts the slides into the file's sections. A moved slide joins the section of
 * the one before it.
 *
 * @param {Xml} xml
 * @param {string[]} numbers the slides in their new order, as the file numbers them
 * @param {number[]} ranks the place that each had
 */
function arrangeSections(xml, numbers, ranks) {
  const lists = [...walk(child(xml.root, 'extLst'))].filter(
    ({ local, parent }) => local === 'sldIdLst' && parent?.local === 'section',
  );
  if (lists.length === 0) return;
  const stays = unmoved(ranks);
  const entries = new Map(
    lists.flatMap((list, section) =>
      list.children.map((each) => [each.attributes.id ?? '', { section, text: xml.slice(each) }]),
    ),
  );
  const texts = lists.map(() => '');
  let section = 0;
  for (const [i, number] of numbers.entries()) {
    const entry = entries.get(number);
    if (!entry) continue;
    if (stays.has(i)) section = Math.max(section, entry.section);
    texts[section] += entry.text;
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
  /** @type {string[]} */
  const kept = [];
  for (const [i, id] of ids.entries()) {
    const link = linkId(items[i], 'id') ?? '';
    const holder = deck.slides[id] ? undefined : await holderOf(job, id, link);
    if (holder) {
      const why = `${holder} links to it, so it is still there.`;
      job.lose({ what: 'deleted slide', slide: id }, why);
    }
    if (deck.slides[id] || holder) kept.push(id);
    else pptx.unlink(origin.main, link);
  }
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
  const order = inOrder(slides).flatMap(([id]) => (kept.includes(id) ? [id] : []));
  const [first, last] = [items[0], items.at(-1)];
  if (!first || !last || order.join() === before.join()) return;
  const ranks = order.map((id) => before.indexOf(id));
  const moved = ranks.map((rank) => /** @type {Element} */ (items[rank]));
  const numbers = moved.map(({ attributes }) => attributes.id ?? '');
  const texts = moved.map((item) => xml.slice(item));
  xml.replace({ start: first.start, end: last.end }, texts.join(''));
  arrangeSections(xml, numbers, ranks);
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
  return blocks.map((id, i) => {
    const shape = /** @type {number} */ (shapes[i]);
    const nth = shapes.slice(0, i).filter((each) => each === shape).length;
    const order = deck.slides[slide]?.blocks[id]?.order ?? '';
    return /** @type {[string, Placed]} */ ([id, { order, part, shape, nth }]);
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
  if (deck.origin?.sha256 !== (await hashOf(file)))
    throw new Error('This is not the file that the deck was imported from');
  const origin = await readPresentation(file);
  const job = new Job(origin, deck, assets);
  const before = reachable(origin.pptx);
  /** @type {[string, Placed][]} */
  const map = [];
  for (const [id, { order }] of inOrder(deck.slides)) {
    const part = origin.parts.get(id)?.part;
    if (!part || !origin.deck.slides[id]) job.lose({ what: 'slide', slide: id });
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
