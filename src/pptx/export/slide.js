import { same } from '../../deck/index.js';
import { child, fitted, walk, Xml } from '../../xml/index.js';
import { kindOf, own, RELATION } from '../ooxml.js';
import { inOrder } from '../order.js';
import { areParas, changed, newShape, patchShape, shapesIn } from '../shape/index.js';
import { canCopy, copyShape, unglue } from './copy.js';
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
    this.places = new Map(Object.keys(this.before.blocks).map((block, i) => [block, i]));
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

  /** @param {string} id a block that was on this slide */
  old(id) {
    const text = this.job.origin.shapes.get(id)?.text ?? '';
    return { text, place: this.places.get(id) ?? -1 };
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
    if (own(this.before.blocks, id)?.content.type === block.content.type) return this.old(id);
    const source = typeof block.src === 'string' ? origin.shapes.get(block.src) : undefined;
    const model = source && own(origin.deck.slides[source.slide]?.blocks ?? {}, block.src);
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
    if (!newShape(block, 'rId0')) {
      this.lose(id, type);
      return undefined;
    }
    const picture =
      type === 'image' && typeof asset === 'string' ? this.links.picture(asset) : undefined;
    if (type === 'image' && !picture) {
      this.lose(id, 'image', 'There is no such picture, or PowerPoint does not show its kind.');
      return undefined;
    }
    const shape = new Xml(newShape(block, picture) ?? '');
    const name = /** @type {Element} */ (child(shape.root.children[0], 'cNvPr'));
    shape.set(name, { id: String(this.nextId()) });
    if (own(this.before.blocks, id)) {
      const why =
        'It was made anew, so what a deck does not know of it is gone, also its animation.';
      this.lose(id, 'content/type', why);
    }
    return { text: fitted(shape.text, this.scope), place: -1 };
  }

  /**
   * The blocks that must stay although the deck has them elsewhere, or has made
   * something of them that cannot be written.
   *
   * @param {Piece[]} pieces
   */
  *stuck(pieces) {
    const { origin } = this.job;
    const written = new Set(pieces.map(({ id }) => id));
    for (const id of Object.keys(this.before.blocks)) {
      if (written.has(id)) continue;
      const isHere = Object.hasOwn(this.slide.blocks, id);
      const shape = /** @type {import('../read.js').ReadShape} */ (origin.shapes.get(id));
      if (isHere) yield id;
      const others = isHere ? [] : this.job.slidesWith(id);
      if (others.length === 0) continue;
      const isGone = !others.some((slide) => this.job.goesOut(slide));
      if (isGone || !canCopy(shape, this.from)) {
        const why = isGone
          ? 'The slide it was moved to cannot be written, so it is still here.'
          : 'It would not work on another slide, so it is still here.';
        this.job.lose({ what: 'moved block', slide: this.id, block: id }, why);
        yield id;
      }
    }
  }

  /** @returns {Promise<Piece[]>} */
  async pieces() {
    /** @type {Piece[]} */
    const pieces = [];
    for (const [id, block] of inOrder(this.slide.blocks)) {
      const old = own(this.before.blocks, id);
      if (old && changed(old, block).every((name) => name === 'order')) {
        pieces.push({ id, ...this.old(id) });
        continue;
      }
      const start = await this.start(id, block);
      if (!start) continue;
      const text = patchShape(start.text, this.scope, block, this.links, {
        id: await this.job.creationId(id),
        isCopy: start.place < 0,
        lose: (what) => this.lose(id, what),
      });
      pieces.push({ id, text, place: start.place });
    }
    for (const id of this.stuck(pieces)) {
      const piece = { id, ...this.old(id) };
      const next = pieces.findIndex(({ place }) => place > piece.place);
      pieces.splice(next < 0 ? pieces.length : next, 0, piece);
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
      const { waited } = stopAnimating(this.xml, ({ attributes }) =>
        gone.has(attributes.spid ?? ''),
      );
      if (waited) {
        const why = 'It waited for the animation of a block that is gone.';
        this.job.lose({ what: 'animation', slide: this.id }, why);
      }
      unglue(this.xml, (id) => gone.has(id));
    }
    for (const [id, { content }] of Object.entries(this.before.blocks)) {
      const block = own(this.slide.blocks, id);
      const now = block?.content.paras ?? [];
      if (
        block?.content.type !== content.type ||
        !areParas(now) ||
        now.length >= (content.paras?.length ?? 0)
      )
        continue;
      const count = Math.max(1, now.length);
      const shape = String(this.job.origin.shapes.get(id)?.shape);
      const { stopped } = stopAnimating(this.xml, (target) => {
        const range = child(target, 'txEl', 'pRg');
        return target.attributes.spid === shape && Number(range?.attributes.end) >= count;
      });
      if (stopped)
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
    if (!same(before.notes, slide.notes ?? []))
      await writeNotes(job, this.id, from, slide.notes ?? []);
  }

  relayout() {
    const { job, slide, from } = this;
    const isLayout =
      Object.hasOwn(job.deck.layouts, slide.layout) &&
      Object.hasOwn(job.origin.deck.layouts, slide.layout);
    const layout = isLayout ? job.origin.parts.get(slide.layout)?.part : undefined;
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
      await job.dropLinks(from.part, from.xml, this.xml, from.links);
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
