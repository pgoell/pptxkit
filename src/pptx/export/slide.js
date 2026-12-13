import { child, declared, walk, Xml } from '../../xml/index.js';
import { kindOf, NAMESPACES, RELATION } from '../ooxml.js';
import { inOrder } from '../order.js';
import { areParas, changed, newShape, patchShape, shapesIn } from '../shape/index.js';
import { copyShape, unglue } from './copy.js';
import { writeNotes } from './notes.js';
import { stopAnimating } from './timing.js';

/**
 * @typedef {import('../../deck/model.js').Block} Block
 * @typedef {import('../../deck/model.js').Slide} Slide
 * @typedef {import('../../xml/index.js').Element} Element
 * @typedef {import('../read.js').ReadPart} ReadPart
 * @typedef {import('./job.js').Job} Job
 *
 * @typedef {{ id: string, text: string, place: number }} Piece a shape as it goes out; `place` is where it was on the slide, or -1
 */

/** @param {Xml} xml */
const shapeIds = (xml) =>
  [...walk(xml.root)].flatMap(({ local, attributes: { id } }) =>
    local === 'cNvPr' && id ? [id] : [],
  );

/** @param {Record<string, string>} scope */
const lacking = (scope) =>
  Object.fromEntries(Object.entries(NAMESPACES).filter(([name]) => scope[name] === undefined));

/**
 * Writes the blocks of one slide.
 */
class SlideWriter {
  /**
   * @param {Job} job
   * @param {string} id
   */
  constructor(job, id) {
    this.job = job;
    this.id = id;
    const { origin, deck } = job;
    this.from = /** @type {ReadPart} */ (origin.parts.get(id));
    this.before = /** @type {Slide} */ (origin.deck.slides[id]);
    this.slide = /** @type {Slide} */ (deck.slides[id]);
    this.xml = new Xml(this.from.xml.text);
    this.scope = child(this.xml.root, 'cSld', 'spTree')?.scope ?? {};
    this.links = job.linksFrom(this.from.part);
    this.lastId = Math.max(1, ...shapeIds(this.xml).map(Number).filter(Number.isFinite));
  }

  nextId = () => ++this.lastId;

  /**
   * @param {string} block
   * @param {string} what
   * @param {string} [why]
   */
  lose(block, what, why) {
    const name = this.slide.blocks[block]?.name;
    const named = typeof name === 'string' && name ? { name } : {};
    this.job.lose({ what, slide: this.id, block, ...named }, why);
  }

  /**
   * The shape that a block starts from: its own, a copy of the one it was copied
   * from, or a new one.
   *
   * @param {string} id
   * @param {Block} block
   * @returns {Promise<{ text: string, place: number } | undefined>}
   */
  async start(id, block) {
    const { origin, pptx } = this.job;
    const own = this.before.blocks[id];
    if (own?.content.type === block.content.type) {
      const text = origin.shapes.get(id)?.text ?? '';
      return { text, place: Object.keys(this.before.blocks).indexOf(id) };
    }
    const source = typeof block.src === 'string' ? origin.shapes.get(block.src) : undefined;
    const model = source && origin.deck.slides[source.slide]?.blocks[block.src];
    if (source && model?.content.type === block.content.type) {
      const from = /** @type {ReadPart} */ (origin.parts.get(source.slide));
      const { scope, nextId } = this;
      const text = await copyShape(pptx, source, from, { part: this.from.part, scope, nextId });
      if (!text) this.lose(id, block.content.type, 'A copy of it would not work in PowerPoint.');
      return text ? { text, place: -1 } : undefined;
    }
    return this.startNew(id, block);
  }

  /**
   * @param {string} id
   * @param {Block} block
   */
  startNew(id, block) {
    const { type, asset } = block.content;
    const picture = type === 'image' ? this.links.picture(String(asset)) : undefined;
    if (type === 'image' && !picture) {
      this.lose(id, 'image', 'There is no such picture, or PowerPoint does not show its kind.');
      return undefined;
    }
    const text = newShape(block, picture);
    if (!text) {
      this.lose(id, type);
      return undefined;
    }
    const shape = new Xml(text);
    const name = /** @type {Element} */ (child(shape.root.children[0], 'cNvPr'));
    shape.set(name, { id: String(this.nextId()) });
    return { text: shape.text, place: -1 };
  }

  /** @returns {Promise<Piece[]>} */
  async pieces() {
    /** @type {Piece[]} */
    const pieces = [];
    for (const [id, block] of inOrder(this.slide.blocks)) {
      const start = await this.start(id, block);
      if (!start) continue;
      const { text, place } = start;
      const isCopy = place < 0;
      const patched = patchShape(text, { ...NAMESPACES, ...this.scope }, block, this.links, {
        id: await this.job.creationId(id),
        isCopy,
        lose: (what) => this.lose(id, what),
      });
      const whole = patched === text && !isCopy ? text : declared(patched, lacking(this.scope), {});
      pieces.push({ id, text: whole, place });
    }
    return pieces;
  }

  /**
   * Puts the shapes into the slide. Those that were there share out their old
   * places, and a new one follows the one before it.
   *
   * @param {Piece[]} pieces
   */
  arrange(pieces) {
    const shapes = shapesIn(this.xml);
    const places = pieces.flatMap(({ place }) => (place < 0 ? [] : [place])).sort((a, b) => a - b);
    const tree = /** @type {Element} */ (child(this.xml.root, 'cSld', 'spTree'));
    const head = child(tree, 'grpSpPr') ?? child(tree, 'nvGrpSpPr');
    const first = shapes[places[0] ?? -1]?.start ?? head?.end ?? tree.inner;
    const texts = [{ start: first, end: first, by: '' }];
    for (const { text, place } of pieces) {
      if (place >= 0) {
        const { start, end } = /** @type {Element} */ (shapes[places[texts.length - 1] ?? 0]);
        texts.push({ start, end, by: '' });
      }
      const last = /** @type {{ by: string }} */ (texts.at(-1));
      last.by += text;
    }
    const gone = shapes.filter((_, i) => !places.includes(i));
    this.xml.splice([
      ...gone.map(({ start, end }) => ({ start, end, by: '' })),
      ...texts.filter(({ start, end, by }) => by !== this.xml.slice({ start, end })),
    ]);
  }

  /** Takes out what pointed at shapes, or at paragraphs, that are not there any more. */
  tidy() {
    const left = new Set(shapeIds(this.xml));
    const gone = new Set(shapeIds(new Xml(this.from.xml.text)).filter((id) => !left.has(id)));
    if (gone.size > 0) {
      stopAnimating(this.xml, ({ attributes }) => gone.has(attributes.spid ?? ''));
      unglue(this.xml, (id) => gone.has(id));
    }
    for (const [id, { content }] of Object.entries(this.before.blocks)) {
      const now = this.slide.blocks[id]?.content.paras;
      if (!areParas(now) || now.length >= (content.paras?.length ?? 0)) continue;
      const count = Math.max(1, now.length);
      const shape = String(this.job.origin.shapes.get(id)?.shape);
      const isPast = stopAnimating(this.xml, (target) => {
        const range = child(target, 'txEl', 'pRg');
        return target.attributes.spid === shape && Number(range?.attributes.end) >= count;
      });
      if (isPast)
        this.lose(
          id,
          'animation',
          'It played paragraphs that are gone, so they now appear at once.',
        );
    }
  }

  /** What a slide has besides its blocks. */
  async settle() {
    const { job, slide, before, from } = this;
    for (const name of changed(before, slide)) {
      if (['order', 'blocks', 'builds', 'notes'].includes(name)) continue;
      if (name === 'hidden') this.xml.set(this.xml.root, { show: slide.hidden ? '0' : undefined });
      else if (name !== 'layout' || !this.relayout()) job.lose({ what: name, slide: this.id });
    }
    if (Object.keys(slide.builds).length > 0) job.lose({ what: 'builds', slide: this.id });
    if (changed(before, slide).includes('notes'))
      await writeNotes(job, this.id, from, slide.notes ?? []);
  }

  relayout() {
    const { job, slide, from } = this;
    const layout = job.deck.layouts[slide.layout] && job.origin.parts.get(slide.layout)?.part;
    if (!layout) return false;
    const old = job.pptx.links(from.part).find((link) => kindOf(link) === 'slideLayout');
    if (old) job.pptx.unlink(from.part, old.id);
    job.pptx.link(from.part, old?.type ?? `${RELATION}slideLayout`, { part: layout });
    return true;
  }

  /** @returns {Promise<string[]>} the ids of the blocks that are on the slide now, back to front */
  async write() {
    const { job, from } = this;
    const pieces = await this.pieces();
    this.arrange(pieces);
    if (this.xml.text !== from.xml.text) this.tidy();
    await this.settle();
    if (this.xml.text !== from.xml.text) {
      const used = await job.usedIn(this.xml, job.pptx.links(from.part));
      for (const id of await job.usedIn(from.xml, from.links))
        if (!used.has(id) && from.links.some((link) => link.id === id))
          job.pptx.unlink(from.part, id);
      job.pptx.write(from.part, this.xml.text);
    }
    return pieces.map(({ id }) => id);
  }
}

/**
 * @param {Job} job
 * @param {string} id
 */
export const writeSlide = (job, id) => new SlideWriter(job, id).write();
