import { declared, walk, Xml } from '../../xml/index.js';
import { kindOf, linkId, linkIdsOf } from '../ooxml.js';

/**
 * @typedef {import('../../package/index.js').Package} Package
 * @typedef {import('../../package/index.js').Link} Link
 * @typedef {import('../../xml/index.js').Element} Element
 * @typedef {import('../read.js').ReadPart} ReadPart
 * @typedef {import('../read.js').ReadShape} ReadShape
 */

/** What two shapes may link to at once. All else belongs to one shape, such as a chart's numbers. */
const SHARED = ['image', 'media', 'video', 'audio', 'slide', 'hyperlink'];
const isShared = (/** @type {Link} */ link) => SHARED.includes(kindOf(link));

/** Where a connector says which shapes it is glued to. */
const GLUE = ['stCxn', 'endCxn'];
const NAMED = ['cNvPr', ...GLUE];

/** @param {Xml} data */
const drawingIn = (data) => [...walk(data.root)].find(({ local }) => local === 'dataModelExt');

/**
 * The link to a SmartArt's picture. The SmartArt's data names it, and the slide
 * that has the link does not.
 *
 * @param {Package} pptx
 * @param {Link[]} links
 * @param {string | undefined} data the link to the SmartArt's data
 */
export async function drawingOf(pptx, links, data) {
  const part = data && links.find(({ id }) => id === data)?.part;
  return part && drawingIn(new Xml(await pptx.text(part)))?.attributes.relId;
}

/**
 * @param {Package} pptx
 * @param {Link} link
 * @param {string} to
 * @returns {Promise<{ id: string, part?: string } | undefined>}
 */
async function copyLink(pptx, link, to) {
  if (link.external) return { id: pptx.link(to, link.type, { address: link.target }) };
  if (!link.part) return undefined;
  const part = isShared(link) ? link.part : await pptx.copy(link.part, isShared);
  return { id: pptx.link(to, link.type, { part }), part };
}

/**
 * A SmartArt without its picture is fine: PowerPoint draws it anew.
 *
 * @param {Package} pptx
 * @param {string} data the copied data of a SmartArt
 * @param {Link[]} links of the slide it comes from
 * @param {string} to
 */
async function copyDrawing(pptx, data, links, to) {
  const xml = new Xml(await pptx.text(data));
  const name = drawingIn(xml);
  const link = links.find(({ id }) => id === name?.attributes.relId);
  const copy = link && (await copyLink(pptx, link, to));
  if (!name) return;
  xml.set(name, { relId: copy?.id });
  pptx.write(data, xml.text);
}

/**
 * @param {Package} pptx
 * @param {Element[]} elements
 * @param {Link[]} links
 * @param {string} to
 * @returns {Promise<Map<string, string>>} the new id of each link
 */
async function copyLinks(pptx, elements, links, to) {
  /** @type {Map<string, string>} */
  const ids = new Map();
  for (const element of elements) {
    for (const { id } of linkIdsOf(element).filter((each) => !ids.has(each.id))) {
      const link = links.find((each) => each.id === id);
      const copy = link && (await copyLink(pptx, link, to));
      if (!copy) continue;
      ids.set(id, copy.id);
      if (copy.part && linkId(element, 'dm') === id) await copyDrawing(pptx, copy.part, links, to);
    }
  }
  return ids;
}

/**
 * Whether a copy of a shape would work. An embedded object names things outside
 * its slide, and a link can lead nowhere.
 *
 * @param {Element[]} elements
 * @param {Link[]} links
 */
const canCopyAll = (elements, links) =>
  elements.every(
    (element) =>
      element.local !== 'oleObj' &&
      element.local !== 'control' &&
      linkIdsOf(element).every(({ id }) =>
        links.some((link) => link.id === id && (link.external || link.part)),
      ),
  );

/**
 * @param {ReadShape} shape
 * @param {ReadPart} from the slide it is on
 */
export const canCopy = (shape, from) =>
  canCopyAll([...walk(new Xml(shape.text, shape.scope).root)], from.links);

/**
 * A copy of an imported shape for a slide, with its own copy of what it links to.
 *
 * @param {Package} pptx
 * @param {ReadShape} shape
 * @param {ReadPart} from the slide it comes from, as it was imported
 * @param {{ part: string, scope: Record<string, string>, nextId: () => number }} to `nextId` gives a shape id that is free on that slide
 * @returns {Promise<string | undefined>} undefined if a copy would not work
 */
export async function copyShape(pptx, shape, from, to) {
  const xml = new Xml(shape.text, shape.scope);
  const elements = [...walk(xml.root)];
  if (!canCopyAll(elements, from.links)) return undefined;
  const links = await copyLinks(pptx, elements, from.links, to.part);
  const ids = new Map();
  for (const { local, attributes } of elements)
    if (local === 'cNvPr' && !ids.has(attributes.id)) ids.set(attributes.id, String(to.nextId()));

  const isElsewhere = to.part !== from.part;
  xml.splice(
    elements.flatMap((element) => {
      const { local, start, inner, end, attributes } = element;
      const id = NAMED.includes(local) ? ids.get(attributes.id) : undefined;
      if (!id && isElsewhere && GLUE.includes(local)) return [{ start, end, by: '' }];
      const linked = linkIdsOf(element).map((each) => [each.name, links.get(each.id)]);
      if (!id && linked.length === 0) return [];
      const by = xml.tag(element, { ...Object.fromEntries(linked), ...(id && { id }) });
      return [{ start, end: inner, by }];
    }),
  );
  return declared(xml.text, shape.scope, to.scope);
}

/**
 * Lets go of the shapes that a connector was glued to.
 *
 * @param {Xml} xml
 * @param {(id: string) => boolean} isGone
 */
export function unglue(xml, isGone) {
  xml.splice(
    [...walk(xml.root)]
      .filter(({ local, attributes: { id = '' } }) => GLUE.includes(local) && isGone(id))
      .map(({ start, end }) => ({ start, end, by: '' })),
  );
}
