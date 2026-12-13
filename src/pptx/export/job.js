import { walk } from '../../xml/index.js';
import { kindOf, linkId, RELATION } from '../ooxml.js';
import { hashOf, linkIdsIn, readXml } from '../read.js';
import { drawingOf } from './copy.js';

/**
 * @typedef {import('../../xml/index.js').Xml} Xml
 * @typedef {import('../../deck/model.js').Deck} Deck
 * @typedef {import('../../package/index.js').Link} Link
 * @typedef {import('../read.js').Assets} Assets
 * @typedef {import('../read.js').Loss} Loss
 * @typedef {import('../read.js').Presentation} Presentation
 * @typedef {import('../shape/index.js').PartLinks} PartLinks
 */

const PICTURES = new Map([
  ['png', 'image/png'],
  ['jpg', 'image/jpeg'],
  ['jpeg', 'image/jpeg'],
  ['gif', 'image/gif'],
  ['bmp', 'image/bmp'],
  ['tif', 'image/tiff'],
  ['tiff', 'image/tiff'],
  ['emf', 'image/x-emf'],
  ['wmf', 'image/x-wmf'],
]);

/** One export: the file that is being changed, and what it cannot hold. */
export class Job {
  /** @type {Loss[]} */
  report = [];
  /** @type {Map<string, string>} the asset that each picture's part holds, also of those that were added */
  #pictures;
  /** @type {Xml | undefined} */
  #main;

  /**
   * @param {Presentation} origin
   * @param {Deck} deck
   * @param {Assets} assets
   */
  constructor(origin, deck, assets) {
    this.origin = origin;
    this.deck = deck;
    this.assets = assets;
    this.pptx = origin.pptx;
    this.#pictures = new Map(origin.pictures);
  }

  /** Whether a slide of the deck goes into the file. @param {string} slide */
  isWritten = (slide) =>
    Object.hasOwn(this.deck.slides, slide) && Object.hasOwn(this.origin.deck.slides, slide);

  /**
   * The slides that have a block, or a copy of it.
   *
   * @param {string} id
   */
  slidesWith = (id) =>
    Object.entries(this.deck.slides).flatMap(([slide, { blocks }]) =>
      Object.hasOwn(blocks, id) || Object.values(blocks).some(({ src }) => src === id)
        ? [slide]
        : [],
    );

  /**
   * Takes out the links that an XML part used and does not use any more.
   *
   * @param {string} part
   * @param {Xml} before
   * @param {Xml} after
   * @param {Link[]} links those that it had before
   */
  async dropLinks(part, before, after, links) {
    const now = this.pptx.links(part);
    const used = await this.usedIn(after, now);
    const old = await this.usedIn(before, links);
    for (const link of now) {
      const isNew = !links.some(({ id }) => id === link.id);
      const isNamed = !['slideLayout', 'notesSlide'].includes(kindOf(link));
      if (isNamed && !used.has(link.id) && (isNew || old.has(link.id)))
        this.pptx.unlink(part, link.id);
    }
  }

  /** The part that lists the slides. `finish` writes it. */
  async main() {
    this.#main ??= await readXml(this.pptx, this.origin.main);
    return this.#main;
  }

  async finish() {
    const { main } = this.origin;
    if (this.#main && this.#main.text !== (await this.pptx.text(main)))
      this.pptx.write(main, this.#main.text);
  }

  /** @param {Omit<Loss, 'why'>} where @param {string} [why] */
  lose(where, why = 'pptxkit cannot write this into a PowerPoint file yet.') {
    this.report.push({ ...where, why });
  }

  /**
   * An id for a shape that is the same each time the deck is exported.
   *
   * @param {string} block
   */
  async creationId(block) {
    const hash = (await hashOf(new TextEncoder().encode(`${this.deck.id}/${block}`))).toUpperCase();
    const parts = [hash.slice(0, 8), hash.slice(8, 12), hash.slice(12, 16), hash.slice(16, 20)];
    return `{${[...parts, hash.slice(20, 32)].join('-')}}`;
  }

  /** @param {string} asset */
  #picture(asset) {
    const known = [...this.#pictures].find(([, name]) => name === asset)?.[0];
    if (known) return known;
    const end = /^[\w-]{1,80}\.(\w+)$/.exec(asset)?.[1]?.toLowerCase();
    const type = PICTURES.get(end ?? '');
    const bytes = Object.hasOwn(this.assets, asset) ? this.assets[asset] : undefined;
    if (!type || !bytes) return undefined;
    const part = this.pptx.freeName(`ppt/media/image.${end}`);
    this.pptx.add(part, bytes, type);
    this.#pictures.set(part, asset);
    return part;
  }

  /**
   * Links to what is linked already are used again.
   *
   * @param {string} from
   * @param {string} kind
   * @param {{ part: string } | { address: string }} to
   */
  #link(from, kind, to) {
    const known = this.pptx
      .links(from)
      .find((link) =>
        'part' in to
          ? link.part === to.part && kindOf(link) === kind
          : link.external && link.target === to.address && kindOf(link) === kind,
      );
    return known?.id ?? this.pptx.link(from, `${RELATION}${kind}`, to);
  }

  /**
   * @param {string} part
   * @returns {PartLinks}
   */
  linksFrom(part) {
    const { parts } = this.origin;
    const links = () => this.pptx.links(part);
    return {
      read: (id) => {
        const link = links().find((each) => each.id === id);
        if (link?.external) return kindOf(link) === 'hyperlink' ? link.target : undefined;
        const slide = [...parts].find(([, each]) => each.part === link?.part)?.[0];
        return link && kindOf(link) === 'slide' && slide ? `#${slide}` : undefined;
      },
      write: (address) => {
        if (address.startsWith('#')) {
          const id = address.slice(1);
          const slide = this.isWritten(id) ? parts.get(id) : undefined;
          return slide
            ? {
                id: this.#link(part, 'slide', { part: slide.part }),
                action: 'ppaction://hlinksldjump',
              }
            : undefined;
        }
        return /^(https?:\/\/|mailto:|tel:)[^\s\p{Cc}\p{Cs}\p{Cn}]+$/iu.test(address)
          ? { id: this.#link(part, 'hyperlink', { address }) }
          : undefined;
      },
      asset: (id) => this.#pictures.get(links().find((each) => each.id === id)?.part ?? ''),
      picture: (asset) => {
        const picture = this.#picture(asset);
        return picture && this.#link(part, 'image', { part: picture });
      },
    };
  }

  /**
   * The ids of the links that a slide uses, also those that only a SmartArt names.
   *
   * @param {Xml} xml
   * @param {Link[]} links
   */
  async usedIn(xml, links) {
    const used = linkIdsIn(xml.root);
    for (const element of walk(xml.root)) {
      const drawing = await drawingOf(this.pptx, links, linkId(element, 'dm'));
      if (drawing) used.add(drawing);
    }
    return used;
  }
}
