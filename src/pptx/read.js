import { openPackage } from '../package/index.js';
import { child, walk, Xml } from '../xml/index.js';
import { isOff, kindOf, linkId, linkIdsOf, readColor, toPx } from './ooxml.js';
import { keysFor } from './order.js';
import { boxOf, identify, readShape, shapesIn, slotOf } from './shape/index.js';
import { isPlain, readParas } from './shape/text.js';

/**
 * @typedef {import('../package/index.js').Package} Package
 * @typedef {import('../package/index.js').Link} Link
 * @typedef {import('../xml/index.js').Element} Element
 * @typedef {import('../deck/model.js').Deck} Deck
 * @typedef {import('../deck/model.js').Slide} Slide
 * @typedef {import('./shape/index.js').PartLinks} PartLinks
 *
 * @typedef {Record<string, Uint8Array>} Assets pictures by name. The name comes from what the picture holds
 *
 * @typedef {object} Loss something that a deck or a file cannot hold as it was
 * @property {string} what such as `SmartArt` or `content/fill`
 * @property {string} why
 * @property {string} [slide] the id of the slide
 * @property {string} [block] the id of the block
 * @property {string} [name] what PowerPoint's selection pane calls the block
 *
 * @typedef {object} ReadShape where a block comes from
 * @property {string} slide
 * @property {number} shape the shape's id in its part; a broken file uses one twice
 * @property {number} nth how many shapes before it have the same id
 * @property {string | undefined} creationId
 * @property {string} text
 * @property {Record<string, string>} scope
 *
 * @typedef {{ part: string, xml: Xml, links: Link[], notes?: string, theme?: string }} ReadPart
 *
 * @typedef {object} Presentation a file, the deck it holds, and where each node of the deck comes from
 * @property {Package} pptx
 * @property {string} main
 * @property {Deck} deck
 * @property {Map<string, ReadPart>} parts by the id of a slide, layout or master
 * @property {Map<string, ReadShape>} shapes by the id of a block
 * @property {Map<string, string>} pictures the name of the asset that each picture's part holds; two parts can hold the same
 * @property {Loss[]} report
 */

const KEPT = 'It can be moved, resized, copied and deleted, but not edited inside.';
const PLAYS = 'PowerPoint still plays it. A deck neither shows nor changes it yet.';

/** @param {Uint8Array} bytes */
export async function hashOf(bytes) {
  const hash = await crypto.subtle.digest('SHA-256', new Uint8Array(bytes));
  return Array.from(new Uint8Array(hash), (byte) => byte.toString(16).padStart(2, '0')).join('');
}

/**
 * @param {Package} pptx
 * @param {string} part
 */
export const readXml = async (pptx, part) => new Xml(await pptx.text(part));

/**
 * @param {Link[]} links
 * @param {string} kind
 */
const partOf = (links, kind) => links.find((link) => kindOf(link) === kind)?.part;

/**
 * The placeholders of a layout or master, by type and index.
 *
 * @param {Xml} xml
 */
export function slotsIn(xml) {
  /** @type {Map<string, Element>} */
  const slots = new Map();
  for (const shape of shapesIn(xml)) {
    const slot = slotOf(shape);
    if (!slot) continue;
    const name = slot.idx ? `${slot.type}-${slot.idx}` : slot.type;
    let key = name;
    for (let i = 2; slots.has(key); i++) key = `${name}-${i}`;
    slots.set(key, shape);
  }
  return slots;
}

/** @param {Xml} xml */
const readSlots = (xml) =>
  Object.fromEntries(
    [...slotsIn(xml)].map(([key, shape]) => {
      const box = boxOf(shape);
      return [key, { ...slotOf(shape), ...(box && { box }) }];
    }),
  );

/** @param {Xml} xml */
function readTheme({ root }) {
  const scheme = child(root, 'themeElements', 'clrScheme');
  const font = (/** @type {string} */ name) =>
    child(root, 'themeElements', 'fontScheme', name, 'latin')?.attributes.typeface ?? '';
  return {
    name: root.attributes.name ?? '',
    colors: Object.fromEntries(
      (scheme?.children ?? []).map((color) => [color.local, readColor(color) ?? '']),
    ),
    fonts: { major: font('majorFont'), minor: font('minorFont') },
  };
}

/** Reads one file into one `Presentation`. The same file always gives the same ids. */
class Reader {
  /** @type {Map<string, ReadPart>} */
  parts = new Map();
  /** @type {Map<string, ReadShape>} */
  shapes = new Map();
  /** @type {Map<string, string>} */
  pictures = new Map();
  /** @type {Loss[]} */
  report = [];
  /** @type {Map<string, string>} the id of each part */
  #ids = new Map();

  /** @param {Package} pptx */
  constructor(pptx) {
    this.pptx = pptx;
  }

  /**
   * @param {string} part
   * @param {string} id
   */
  async #open(part, id) {
    /** @type {ReadPart} */
    const opened = {
      part,
      xml: await readXml(this.pptx, part),
      links: this.pptx.links(part),
    };
    this.parts.set(id, opened);
    this.#ids.set(part, id);
    return opened;
  }

  /** An id that no slide or block can have. @param {string} part */
  #idFor(part) {
    const stem = part.replace(/^.*\/|\.[^.]*$/g, '').replace(/[^A-Za-z0-9_-]/g, '_');
    const isTaken = /^s\d/.test(stem) || stem === '__proto__';
    const name = isTaken ? `part-${stem.slice(0, 50)}` : stem.slice(0, 50) || 'part';
    let id = name;
    for (let i = 2; this.parts.has(id); i++) id = `${name}-${i}`;
    return id;
  }

  /** @param {Link[]} links */
  async #name(links) {
    for (const link of links) {
      if (kindOf(link) !== 'image' || !link.part || this.pictures.has(link.part)) continue;
      const hash = await hashOf(await this.pptx.read(link.part));
      const end = /\.([a-z0-9]+)$/i.exec(link.part)?.[1]?.toLowerCase() ?? 'bin';
      this.pictures.set(link.part, `${hash.slice(0, 16)}.${end}`);
    }
  }

  /**
   * @param {Link[]} links
   * @returns {PartLinks}
   */
  #linksFor(links) {
    const find = (/** @type {string} */ id) => links.find((link) => link.id === id);
    return {
      read: (id) => {
        const link = find(id);
        if (link?.external) return kindOf(link) === 'hyperlink' ? link.target : undefined;
        const slide = link && kindOf(link) === 'slide' && this.#ids.get(link.part ?? '');
        return slide ? `#${slide}` : undefined;
      },
      asset: (id) => this.pictures.get(find(id)?.part ?? ''),
      write: () => undefined,
      picture: () => undefined,
    };
  }

  /** @param {string} main */
  async readMasters(main) {
    /** @type {Deck['masters']} */
    const masters = {};
    /** @type {Deck['layouts']} */
    const layouts = {};
    /** @type {Record<string, any>} */
    let theme = {};
    for (const part of this.#listed(await readXml(this.pptx, main), main, 'sldMasterIdLst')) {
      const id = this.#idFor(part);
      const master = await this.#open(part, id);
      const themePart = partOf(master.links, 'theme');
      const own = themePart && readTheme(await readXml(this.pptx, themePart));
      if (themePart) master.theme = themePart;
      const isFirst = Object.keys(masters).length === 0;
      if (isFirst && own) theme = own;
      masters[id] = { slots: readSlots(master.xml), ...(!isFirst && own && { theme: own }) };
      for (const layoutPart of this.#listed(master.xml, part, 'sldLayoutIdLst')) {
        const layoutId = this.#idFor(layoutPart);
        const { xml } = await this.#open(layoutPart, layoutId);
        layouts[layoutId] = {
          name: child(xml.root, 'cSld')?.attributes.name ?? '',
          master: id,
          slots: readSlots(xml),
        };
      }
    }
    return { masters, layouts, theme };
  }

  /**
   * The parts that a list such as `sldIdLst` names.
   *
   * @param {Xml} xml
   * @param {string} from
   * @param {string} list
   */
  #listed(xml, from, list) {
    const links = this.pptx.links(from);
    return (child(xml.root, list)?.children ?? []).map((item) => {
      const part = links.find(({ id }) => id === linkId(item, 'id'))?.part;
      if (!part) throw new Error(`${from} lists something in ${list} that the file does not have`);
      return part;
    });
  }

  /** @param {string} main */
  async readSlides(main) {
    const xml = await readXml(this.pptx, main);
    const parts = this.#listed(xml, main, 'sldIdLst');
    const items = child(xml.root, 'sldIdLst')?.children ?? [];
    const ids = items.map(({ attributes }) => `s${attributes.id}`);
    for (const [i, part] of parts.entries()) await this.#open(part, /** @type {string} */ (ids[i]));
    const keys = keysFor(ids.length);
    /** @type {Deck['slides']} */
    const slides = {};
    for (const [i, id] of ids.entries()) slides[id] = await this.#slide(id, keys[i] ?? '');
    return slides;
  }

  /**
   * @param {string} id
   * @param {string} order
   * @returns {Promise<Slide>}
   */
  async #slide(id, order) {
    const slide = /** @type {ReadPart} */ (this.parts.get(id));
    const { xml, links } = slide;
    await this.#name(links);
    const names = new Set([...walk(xml.root)].map(({ local }) => local));
    if (names.has('timing')) this.report.push({ what: 'animation', why: PLAYS, slide: id });
    if (names.has('transition')) this.report.push({ what: 'transition', why: PLAYS, slide: id });
    const notes = partOf(links, 'notesSlide');
    if (notes) slide.notes = notes;
    return {
      order,
      layout: this.#ids.get(partOf(links, 'slideLayout') ?? '') ?? '',
      notes: notes ? await this.#notes(notes, id) : [],
      ...(isOff(xml.root.attributes.show) && { hidden: true }),
      blocks: this.#blocks(id, xml, this.#linksFor(links)),
      builds: {},
    };
  }

  /** @param {string} part @param {string} slide */
  async #notes(part, slide) {
    const xml = await readXml(this.pptx, part);
    const body = notesBody(xml);
    if (body && !isPlain(body))
      this.report.push({
        what: 'notes',
        why: 'They hold a formula, so they stay as they are.',
        slide,
      });
    if (!body || !isPlain(body)) return [];
    const paras = readParas(xml, body, this.#linksFor(this.pptx.links(part)));
    return paras.every(({ runs }) => runs.length === 0) ? [] : paras;
  }

  /**
   * @param {string} slide
   * @param {Xml} xml
   * @param {PartLinks} links
   */
  #blocks(slide, xml, links) {
    const found = shapesIn(xml);
    const keys = keysFor(found.length);
    /** @type {Map<number, number>} */
    const counts = new Map();
    /** @type {Slide['blocks']} */
    const blocks = {};
    for (const [i, element] of found.entries()) {
      const { shape, creationId } = identify(element);
      const nth = counts.get(shape) ?? 0;
      counts.set(shape, nth + 1);
      const id = `${slide}-${shape}${nth ? `-${nth + 1}` : ''}`;
      const scope = element.parent?.scope ?? {};
      this.shapes.set(id, { slide, shape, nth, creationId, text: xml.slice(element), scope });
      const look = readShape(xml, element, links);
      blocks[id] = { order: keys[i] ?? '', src: id, ...look };
      const { type, label } = look.content;
      if (type === 'foreign')
        this.report.push({ what: label, why: KEPT, slide, block: id, name: look.name });
    }
    return blocks;
  }
}

/** @param {Xml} xml a notes slide */
export function notesBody(xml) {
  const shape = shapesIn(xml).find((each) => slotOf(each)?.type === 'body');
  return child(shape, 'txBody');
}

/**
 * @param {Uint8Array} file
 * @returns {Promise<Presentation>}
 */
export async function readPresentation(file) {
  const pptx = await openPackage(file);
  const main = partOf(pptx.links(''), 'officeDocument');
  if (!main) throw new Error('Not a PowerPoint file: it names no main part');
  const { root } = await readXml(pptx, main);
  if (root.local !== 'presentation') throw new Error('Not a PowerPoint file: it has no slides');
  if (root.scope[root.prefix.slice(0, -1)]?.startsWith('http://purl.oclc.org/'))
    throw new Error(
      'This is a Strict Open XML file. Save it as a normal .pptx in PowerPoint first.',
    );
  const reader = new Reader(pptx);
  const frame = await reader.readMasters(main);
  const slides = await reader.readSlides(main);
  const core = partOf(pptx.links(''), 'core-properties');
  const about = core && (await readXml(pptx, core));
  const title = about && child(about.root, 'title');
  const size = child(root, 'sldSz')?.attributes;
  return {
    pptx,
    main,
    deck: {
      schema: 1,
      id: 'origin',
      version: 0,
      title: about && title ? about.textIn(title) : '',
      size: { w: toPx(size?.cx ?? '12192000'), h: toPx(size?.cy ?? '6858000') },
      ...frame,
      slides,
    },
    parts: reader.parts,
    shapes: reader.shapes,
    pictures: reader.pictures,
    report: reader.report,
  };
}

/**
 * The ids of all links that an XML part uses.
 *
 * @param {Element} root
 */
export const linkIdsIn = (root) =>
  new Set([...walk(root)].flatMap((element) => linkIdsOf(element).map(({ id }) => id)));
