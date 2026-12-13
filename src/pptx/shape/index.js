import { child, fitted, isWritten, walk, Xml } from '../../xml/index.js';
import {
  colorXml,
  isWritable,
  linkId,
  own,
  readColor,
  toDegrees,
  toEmu,
  toFlag,
  toPx,
} from '../ooxml.js';
import { PRESETS } from './presets.js';
import { areParas, changed, isPlain, readParas, writeParas } from './text.js';

export { areParas, changed };

/**
 * @typedef {import('../../xml/index.js').Element} Element
 * @typedef {import('../../deck/model.js').Block} Block
 * @typedef {import('../../deck/model.js').Box} Box
 * @typedef {import('./text.js').Links} TextLinks
 * @typedef {import('./text.js').Para} Para
 *
 * @typedef {{ type: string, idx: number }} Slot the placeholder of the layout that a block fills
 *
 * @typedef {object} PartLinks what a shape needs to know about the part it is in
 * @property {TextLinks['read']} read
 * @property {TextLinks['write']} write
 * @property {(id: string) => string | undefined} asset the name of the picture a link leads to
 * @property {(asset: string) => string | undefined} picture a link to a picture
 *
 * @typedef {import('../../deck/model.js').Fields & { box?: Box, content: Block['content'] }} Look all of a block but its place among the others
 * @typedef {(what: string) => void} Lose is told what cannot be written
 */

const SHAPES = ['sp', 'pic', 'graphicFrame', 'grpSp', 'cxnSp', 'contentPart', 'AlternateContent'];
const FILLS = ['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'];
const PROPERTIES = [
  ...['xfrm', 'custGeom', 'prstGeom', ...FILLS],
  ...['ln', 'effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst'],
];
const IN_SHAPE = ['nvSpPr', 'spPr', 'style', 'txBody', 'extLst'];
const IN_FRAME = ['off', 'ext', 'chOff', 'chExt'];
const IN_NAME = ['hlinkClick', 'hlinkHover', 'extLst'];
const CREATION = '{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}';
const SLOTS =
  /^(title|body|ctrTitle|subTitle|dt|sldNum|ftr|hdr|obj|chart|tbl|clipArt|dgm|media|sldImg|pic)$/;

/**
 * The shapes of a slide, a layout or a master, back to front. A group is one
 * shape, and so is what comes in several versions for old and new programs.
 *
 * @param {Xml} xml
 */
export const shapesIn = (xml) =>
  (child(xml.root, 'cSld', 'spTree')?.children ?? []).filter(({ local }) => SHAPES.includes(local));

/**
 * The versions of a shape, all of which must move together. Most have one.
 *
 * @param {Element} shape
 * @returns {Element[]}
 */
const versionsOf = (shape) =>
  shape.local === 'AlternateContent'
    ? shape.children.flatMap(({ children }) =>
        children.filter(({ local }) => SHAPES.includes(local)).flatMap(versionsOf),
      )
    : [shape];

/** @param {Element} shape */
const aboutOf = (shape) => shape.children.find(({ local }) => /^nv.*Pr$/.test(local));

/** @param {Element} shape one version */
const nameOf = (shape) => child(aboutOf(shape), 'cNvPr');

/** @param {Element} shape one version */
const holderOf = (shape) =>
  child(shape, 'spPr') ??
  child(shape, 'grpSpPr') ??
  (['graphicFrame', 'contentPart'].includes(shape.local) ? shape : undefined);

/** @param {Element} shape */
const creationOf = (shape) =>
  [...walk(child(nameOf(shape), 'extLst'))].find(({ local }) => local === 'creationId');

/** @param {Element} shape */
export function identify(shape) {
  const [first] = versionsOf(shape);
  return {
    shape: Number(first && nameOf(first)?.attributes.id),
    creationId: first && creationOf(first)?.attributes.id,
  };
}

/**
 * @param {Element} shape one version
 * @returns {Slot | undefined}
 */
export function slotOf(shape) {
  const place = child(aboutOf(shape), 'nvPr', 'ph');
  if (!place) return undefined;
  return { type: place.attributes.type ?? 'obj', idx: Number(place.attributes.idx ?? 0) };
}

/**
 * @param {Element} shape one version
 * @returns {Box | undefined}
 */
export function boxOf(shape) {
  const frame = child(holderOf(shape), 'xfrm');
  const [off, ext] = [child(frame, 'off'), child(frame, 'ext')];
  if (!frame || !off || !ext) return undefined;
  const box = {
    x: toPx(off.attributes.x),
    y: toPx(off.attributes.y),
    w: Math.max(0, toPx(ext.attributes.cx)),
    h: Math.max(0, toPx(ext.attributes.cy)),
  };
  if (!Object.values(box).every(Number.isFinite)) return undefined;
  const rot = toDegrees(frame.attributes.rot);
  return { ...box, ...(rot !== 0 && { rot }) };
}

const FRAMES = new Map([
  ['table', 'table'],
  ['chart', 'chart'],
  ['chartex', 'chart'],
  ['diagram', 'SmartArt'],
  ['ole', 'embedded object'],
]);

/**
 * @param {Element} shape
 * @returns {Record<string, any> & { type: string }}
 */
function foreign(shape) {
  const labels = new Map([
    ['grpSp', 'group'],
    ['contentPart', 'ink'],
    ['pic', 'linked picture'],
    ['sp', 'shape with a formula'],
  ]);
  const uri = child(shape, 'graphic', 'graphicData')?.attributes.uri?.split('/').at(-1) ?? '';
  const media = child(aboutOf(shape), 'nvPr')?.children.find(({ local }) =>
    /^(video|audio|quickTime|wav)/i.test(local),
  );
  const label = media
    ? /^(audio|wav)/i.test(media.local)
      ? 'audio'
      : 'video'
    : (labels.get(shape.local) ?? FRAMES.get(uri) ?? 'unknown object');
  return { type: 'foreign', label };
}

/** @param {Element | undefined} holder */
function fillOf(holder) {
  const fill = holder?.children.find(({ local }) => FILLS.includes(local));
  const names = new Map([
    ['noFill', 'none'],
    ['gradFill', 'gradient'],
    ['blipFill', 'picture'],
    ['pattFill', 'pattern'],
  ]);
  return fill && (readColor(fill) ?? names.get(fill.local));
}

/**
 * @param {Xml} xml
 * @param {Element} shape a `sp` or `cxnSp`
 * @param {PartLinks} links
 */
function drawn(xml, shape, links) {
  const body = child(shape, 'txBody');
  if (body && !isPlain(body)) return foreign(shape);
  const holder = child(shape, 'spPr');
  const isText =
    slotOf(shape) !== undefined || toFlag(child(aboutOf(shape), 'cNvSpPr')?.attributes.txBox);
  const geom = child(holder, 'custGeom')
    ? 'custom'
    : (child(holder, 'prstGeom')?.attributes.prst ?? 'rect');
  const fill = fillOf(holder);
  return {
    type: isText ? 'text' : 'shape',
    ...(!isText && { geom }),
    ...(fill && { fill }),
    ...(shape.local === 'sp' && { paras: body ? readParas(xml, body, links) : [{ runs: [] }] }),
  };
}

/**
 * @param {Xml} xml
 * @param {Element} shape
 * @param {PartLinks} links
 * @returns {Record<string, any> & { type: string }}
 */
function contentOf(xml, shape, links) {
  const [first] = versionsOf(shape);
  if (first && first !== shape) return foreign(first);
  if (shape.local === 'sp' || shape.local === 'cxnSp') return drawn(xml, shape, links);
  const asset = links.asset(linkId(child(shape, 'blipFill', 'blip'), 'embed') ?? '');
  const content = foreign(shape);
  return shape.local === 'pic' && asset && content.label === 'linked picture'
    ? { type: 'image', asset }
    : content;
}

/**
 * @param {Xml} xml
 * @param {Element} shape
 * @param {PartLinks} links
 * @returns {Look}
 */
export function readShape(xml, shape, links) {
  const first = versionsOf(shape)[0] ?? shape;
  const { name = '', descr, hidden } = nameOf(first)?.attributes ?? {};
  const [slot, box] = [slotOf(first), boxOf(first)];
  return {
    name,
    ...(descr && { alt: descr }),
    ...(toFlag(hidden) && { hidden: true }),
    ...(slot && { slot }),
    ...(box && { box }),
    content: contentOf(xml, shape, links),
  };
}

/**
 * Does something to every version of a shape.
 *
 * @param {() => Element} find
 * @param {(version: () => Element) => void} change is given a way to look the version up, also after it has changed something
 */
function each(find, change) {
  for (let i = 0; i < versionsOf(find()).length; i++)
    change(() => /** @type {Element} */ (versionsOf(find())[i]));
}

/**
 * @param {Xml} xml one shape, or a layout with several
 * @param {() => Element} find looks the shape up, also after a change
 * @param {Box | undefined} box undefined gives the place back to the layout
 * @returns {boolean} false if this kind of shape cannot have it
 */
export function setBox(xml, find, box) {
  const versions = versionsOf(find());
  const isInSlot = versions.every((version) => slotOf(version) && child(version, 'spPr'));
  const canHave = versions.every((version) => child(version, 'spPr') || boxOf(version));
  if (versions.length === 0 || !canHave || (box ? !isWritable(box) : !isInSlot)) return false;
  each(find, (version) => {
    const holder = () => /** @type {Element} */ (holderOf(version()));
    const frame = () => /** @type {Element} */ (child(holder(), 'xfrm'));
    if (!box) return xml.put(holder(), ['xfrm'], '', PROPERTIES);
    if (!frame()) xml.put(holder(), ['xfrm'], '<a:xfrm/>', PROPERTIES);
    const [off, ext] = [
      `<a:off x="${toEmu(box.x)}" y="${toEmu(box.y)}"/>`,
      `<a:ext cx="${toEmu(box.w)}" cy="${toEmu(box.h)}"/>`,
    ];
    xml.put(frame(), ['off'], off, IN_FRAME);
    xml.put(frame(), ['ext'], ext, IN_FRAME);
    xml.set(frame(), { rot: box.rot ? String(Math.round(box.rot * 60_000)) : undefined });
  });
  return true;
}

/**
 * Gives a shape an id by which a later version of the file can be matched.
 * PowerPoint gives one only to shapes it makes itself.
 *
 * @param {Xml} xml one shape
 * @param {string} id
 * @param {boolean} isCopy whether the ids in it belong to another shape
 */
function mark(xml, id, isCopy) {
  if (isCopy) {
    const olds = [...walk(xml.root)].filter(({ local }) => local === 'creationId');
    const own = creationOf(/** @type {Element} */ (versionsOf(xml.root)[0]));
    const part = (/** @type {number} */ i) => (i + 1).toString(16).padStart(4, '0').toUpperCase();
    xml.splice(
      olds.map((old, i) => {
        const its =
          old.attributes.id === own?.attributes.id ? id : id.replace(/....}$/, `${part(i)}}`);
        return { start: old.start, end: old.inner, by: xml.tag(old, { id: its }) };
      }),
    );
  }
  each(
    () => xml.root,
    (version) => {
      const name = () => /** @type {Element} */ (nameOf(version()));
      if (creationOf(version())) return;
      const ext = `<a:ext uri="${CREATION}"><a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" id="${id}"/></a:ext>`;
      const list = child(name(), 'extLst');
      if (list && list.innerEnd > list.inner)
        xml.replace({ start: list.innerEnd, end: list.innerEnd }, fitted(ext, list.scope));
      else xml.put(name(), ['extLst'], `<a:extLst>${ext}</a:extLst>`, IN_NAME);
    },
  );
}

/**
 * How to write each property of a block's content. Each gives back false for a
 * value that cannot be written.
 *
 * @type {Record<string, (xml: Xml, value: any, links: PartLinks, lose: Lose) => boolean>}
 */
const CONTENT = {
  paras(xml, value, links, lose) {
    const paras = value ?? [];
    if (xml.root.local !== 'sp' || !areParas(paras)) return false;
    const empty = '<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>';
    if (!child(xml.root, 'txBody')) xml.put(xml.root, ['txBody'], empty, IN_SHAPE);
    writeParas(xml, /** @type {Element} */ (child(xml.root, 'txBody')), paras, links, lose);
    return true;
  },
  fill(xml, value) {
    const holder = child(xml.root, 'spPr');
    const color = colorXml(value);
    if (!holder || (value !== undefined && value !== 'none' && !color)) return false;
    const fill = color ? `<a:solidFill>${color}</a:solidFill>` : value ? '<a:noFill/>' : '';
    xml.put(
      holder,
      FILLS.toSorted((a) => (a === 'solidFill' ? -1 : 0)),
      fill,
      PROPERTIES,
    );
    return true;
  },
  geom(xml, value) {
    const holder = child(xml.root, 'spPr');
    const name = value ?? 'rect';
    if (!holder || !PRESETS.has(name)) return false;
    const geom = `<a:prstGeom prst="${name}"><a:avLst/></a:prstGeom>`;
    xml.put(holder, ['prstGeom', 'custGeom'], geom, PROPERTIES);
    return true;
  },
  asset(xml, value, links) {
    const blip = child(xml.root, 'blipFill', 'blip');
    const id = typeof value === 'string' ? links.picture(value) : undefined;
    if (!blip || !id) return false;
    const old = Object.keys(blip.attributes).find((name) => name.endsWith(':embed'));
    xml.set(blip, { [old ?? 'r:embed']: id });
    const now = /** @type {Element} */ (child(xml.root, 'blipFill', 'blip'));
    xml.put(now, ['extLst'], '', ['extLst']);
    return true;
  },
};

/** @type {Record<string, (xml: Xml, value: any) => boolean>} */
const BLOCK = {
  name: (xml, value) => rename(xml, 'name', value ?? ''),
  alt: (xml, value) => rename(xml, 'descr', value),
  hidden: (xml, value) => rename(xml, 'hidden', value ? '1' : undefined),
  box: (xml, value) => setBox(xml, () => xml.root, value),
};

/**
 * @param {Xml} xml
 * @param {string} attribute
 * @param {unknown} value
 */
function rename(xml, attribute, value) {
  if (value !== undefined && (typeof value !== 'string' || !isWritten(value))) return false;
  each(
    () => xml.root,
    (version) => xml.set(/** @type {Element} */ (nameOf(version())), { [attribute]: value }),
  );
  return true;
}

/** What only the deck needs, or what is written elsewhere. */
const ELSEWHERE = ['order', 'locked', 'src', 'content'];

/**
 * Changes one shape from what it says to what a block says. What a deck does
 * not know of it stays.
 *
 * @param {string} text the shape
 * @param {Record<string, string>} scope
 * @param {Look} to of the same type as the shape
 * @param {PartLinks} links
 * @param {{ id: string, isCopy: boolean, lose: Lose }} options `id` is its new creation id
 * @returns {string}
 */
export function patchShape(text, scope, to, links, { id, isCopy, lose }) {
  const xml = new Xml(text, scope);
  const from = readShape(xml, xml.root, links);
  for (const name of changed(from, to)) {
    if (!ELSEWHERE.includes(name) && !own(BLOCK, name)?.(xml, to[name])) lose(name);
  }
  for (const name of changed(from.content, to.content)) {
    if (!own(CONTENT, name)?.(xml, to.content[name], links, lose)) lose(`content/${name}`);
  }
  if (isCopy || xml.text !== text) mark(xml, id, isCopy);
  return xml.text;
}

/**
 * The plainest shape that can hold a new block.
 *
 * @param {Look} block
 * @param {string} [picture] the link to its picture, if it is one
 * @returns {string | undefined} undefined if no shape can be made for it
 */
export function newShape({ slot, box, content }, picture) {
  const isSlot =
    typeof slot?.type === 'string' &&
    SLOTS.test(slot.type) &&
    Number.isInteger(slot.idx) &&
    slot.idx >= 0 &&
    slot.idx < 2 ** 32;
  if (!isSlot && !isWritable(box)) return undefined;
  const place = isSlot
    ? `<p:nvPr><p:ph type="${slot.type}" idx="${slot.idx}"/></p:nvPr>`
    : '<p:nvPr/>';
  const rect = isSlot ? '' : '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';
  const name = '<p:cNvPr id="0" name=""/>';
  const body = '<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p/></p:txBody>';
  if (content.type === 'text' || content.type === 'shape') {
    const about = content.type === 'text' && !isSlot ? '<p:cNvSpPr txBox="1"/>' : '<p:cNvSpPr/>';
    return `<p:sp><p:nvSpPr>${name}${about}${place}</p:nvSpPr><p:spPr>${rect}</p:spPr>${body}</p:sp>`;
  }
  if (content.type !== 'image' || !picture) return undefined;
  return `<p:pic><p:nvPicPr>${name}<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>${place}</p:nvPicPr><p:blipFill><a:blip r:embed="${picture}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${rect}</p:spPr></p:pic>`;
}
