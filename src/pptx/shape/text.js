import { isObject, same } from '../../deck/index.js';
import { child, declared, fitted, isWritten, written, Xml } from '../../xml/index.js';
import { colorXml, linkId, own, readColor, toFlag, toTextPx } from '../ooxml.js';

/**
 * @typedef {import('../../xml/index.js').Element} Element
 *
 * @typedef {object} Run text of one look. What is left out comes from the paragraph, the layout or the master
 * @property {string} text a `\n` is a line break inside the paragraph
 * @property {boolean} [bold]
 * @property {boolean} [italic]
 * @property {boolean} [underline]
 * @property {number} [size] in px, as everything on the slide: 2 px are 1 pt
 * @property {string} [color] such as `#1f3864`, `accent1` or `accent1+lumMod:75000`
 * @property {string} [font]
 * @property {string} [link] a web address, or `#` and the id of a slide
 * @property {string} [field] what PowerPoint fills in, such as `slidenum`
 *
 * @typedef {{ runs: Run[], level?: number, align?: 'left' | 'center' | 'right' | 'justify' }} Para
 *
 * @typedef {object} Links what a text needs to know about the part it is in
 * @property {(id: string, action: string | undefined) => string | undefined} read
 * @property {(link: string) => { id: string, action?: string } | undefined} write
 *
 * @typedef {{ run: Run, look: string, start: number, end: number, first: Element }} ReadRun
 * @typedef {{ para: Para, element: Element, runs: ReadRun[] }} ReadPara
 */

const ALIGN = { left: 'l', center: 'ctr', right: 'r', justify: 'just' };
const LOOK = [
  ...['ln', 'noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill', 'effectLst'],
  ...['effectDag', 'highlight', 'uLnTx', 'uLn', 'uFillTx', 'uFill', 'latin', 'ea', 'cs', 'sym'],
  ...['hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst'],
];
const FILLS = ['solidFill', 'noFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'];
/** What a spell checker and the keyboard leave in a run, which splits a word in two. */
const NOISE = ['lang', 'altLang', 'dirty', 'err', 'noProof', 'smtClean', 'smtId', 'bmk'];
/** What PowerPoint puts on the clipboard for a line break inside a paragraph. */
const SOFT_BREAK = '\v';
const FIELD_ID = '{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}';

/**
 * @param {Element | undefined} look
 * @param {Links} links
 * @returns {Partial<Run>}
 */
function readLook(look, links) {
  if (!look) return {};
  const { b, i, u, sz } = look.attributes;
  const color = readColor(child(look, 'solidFill'));
  const font = child(look, 'latin')?.attributes.typeface;
  const click = child(look, 'hlinkClick');
  const link = click && links.read(linkId(click, 'id') ?? '', click.attributes.action);
  return {
    ...(b !== undefined && { bold: toFlag(b) }),
    ...(i !== undefined && { italic: toFlag(i) }),
    ...(u !== undefined && { underline: u !== 'none' }),
    ...(sz !== undefined && { size: toTextPx(sz) }),
    ...(color !== undefined && { color }),
    ...(font !== undefined && { font }),
    ...(link !== undefined && { link }),
  };
}

/**
 * @param {Xml} xml
 * @param {Element} element a `r`, `br` or `fld`
 * @param {Links} links
 * @returns {ReadRun}
 */
function readRun(xml, element, links) {
  const look = child(element, 'rPr');
  const kept = Object.entries(look?.attributes ?? {}).filter(([name]) => !NOISE.includes(name));
  const text = child(element, 't');
  const { type } = element.attributes;
  return {
    run: {
      text: element.local === 'br' ? '\n' : text ? xml.textIn(text) : '',
      ...readLook(look, links),
      ...(element.local === 'fld' && { field: type ?? '' }),
    },
    look: JSON.stringify([
      kept.sort(([a], [b]) => (a < b ? -1 : 1)),
      look ? xml.text.slice(look.inner, look.innerEnd) : '',
      ...(element.local === 'fld' ? [element.start] : []),
    ]),
    start: element.start,
    end: element.end,
    first: element,
  };
}

/**
 * @param {Xml} xml
 * @param {Element} element
 * @param {Links} links
 * @returns {ReadPara}
 */
function readPara(xml, element, links) {
  /** @type {ReadRun[]} */
  const runs = [];
  for (const each of element.children) {
    if (!['r', 'br', 'fld'].includes(each.local)) continue;
    const next = readRun(xml, each, links);
    const last = runs.at(-1);
    if (last?.look === next.look) {
      last.run = { ...last.run, text: last.run.text + next.run.text };
      last.end = next.end;
    } else runs.push(next);
  }
  const { lvl, algn } = child(element, 'pPr')?.attributes ?? {};
  const align = /** @type {[Para['align'], string][]} */ (Object.entries(ALIGN)).find(
    ([, name]) => name === algn,
  )?.[0];
  return {
    para: {
      runs: runs.map(({ run }) => run),
      ...(Number(lvl) > 0 && { level: Number(lvl) }),
      ...(align && { align }),
    },
    element,
    runs,
  };
}

/** @param {Element} body */
const parasIn = (body) => body.children.filter(({ local }) => local === 'p');

/**
 * Whether a deck can say all that a text holds. A formula, for one, it cannot.
 *
 * @param {Element} body
 */
export const isPlain = (body) =>
  parasIn(body).every(({ children }) =>
    children.every(({ local }) => ['pPr', 'r', 'br', 'fld', 'endParaRPr'].includes(local)),
  );

/**
 * @param {Xml} xml
 * @param {Element} body a `txBody`
 * @param {Links} links
 */
export const readParas = (xml, body, links) =>
  parasIn(body).map((element) => readPara(xml, element, links).para);

/** @type {Record<string, (value: any) => boolean>} */
const RUN = {
  text: (value) => typeof value === 'string',
  bold: (value) => typeof value === 'boolean',
  italic: (value) => typeof value === 'boolean',
  underline: (value) => typeof value === 'boolean',
  size: (value) => typeof value === 'number' && value >= 2 && value <= 8000,
  color: (value) => typeof value === 'string',
  font: (value) => typeof value === 'string' && isWritten(value),
  link: (value) => typeof value === 'string',
  field: (value) => typeof value === 'string' && isWritten(value),
};

/** @param {unknown} run */
const isRun = (run) =>
  isObject(run) &&
  run.text !== undefined &&
  Object.entries(run).every(([name, value]) => own(RUN, name)?.(value) ?? true);

/**
 * @param {unknown} paras
 * @returns {paras is Para[]}
 */
export const areParas = (paras) =>
  Array.isArray(paras) &&
  paras.every(
    (para) =>
      isObject(para) &&
      Array.isArray(para.runs) &&
      para.runs.every(isRun) &&
      (para.level === undefined || [0, 1, 2, 3, 4, 5, 6, 7, 8].includes(para.level)) &&
      (para.align === undefined ||
        (typeof para.align === 'string' && Object.hasOwn(ALIGN, para.align))),
  );

/** Above so many comparisons, items between the two ends only pair up in turn. */
const MOST_COMPARED = 1_000_000;

/**
 * The longest row of items that two lists share, as pairs of places.
 *
 * @param {number} rows
 * @param {number} columns
 * @param {(i: number, j: number) => boolean} is
 * @returns {[number, number][]}
 */
function shared(rows, columns, is) {
  if (rows * columns > MOST_COMPARED) return [];
  const width = columns + 1;
  const lengths = new Uint32Array((rows + 1) * width);
  const at = (/** @type {number} */ i, /** @type {number} */ j) => lengths[i * width + j] ?? 0;
  for (let i = rows - 1; i >= 0; i--)
    for (let j = columns - 1; j >= 0; j--)
      lengths[i * width + j] = is(i, j)
        ? at(i + 1, j + 1) + 1
        : Math.max(at(i + 1, j), at(i, j + 1));
  /** @type {[number, number][]} */
  const pairs = [];
  for (let i = 0, j = 0; i < rows && j < columns; ) {
    if (is(i, j)) pairs.push([i++, j++]);
    else if (at(i + 1, j) >= at(i, j + 1)) i++;
    else j++;
  }
  return pairs;
}

/**
 * Finds for each new item the old one it comes from. Items that stayed the same
 * keep theirs. Those between them pair up in turn, and one too many takes after
 * the one before it.
 *
 * @template Old, New
 * @param {Old[]} olds
 * @param {New[]} news
 * @param {(a: Old, b: New) => boolean} isSame
 * @returns {{ item: New, from: Old | undefined, isSame: boolean }[]}
 */
function pair(olds, news, isSame) {
  const is = (/** @type {number} */ i, /** @type {number} */ j) =>
    isSame(/** @type {Old} */ (olds[i]), /** @type {New} */ (news[j]));
  const most = Math.min(olds.length, news.length);
  let head = 0;
  while (head < most && is(head, head)) head++;
  let tail = 0;
  while (tail < most - head && is(olds.length - 1 - tail, news.length - 1 - tail)) tail++;
  const [rows, columns] = [olds.length - head - tail, news.length - head - tail];
  const anchors = shared(rows, columns, (i, j) => is(head + i, head + j));
  const same = new Map(anchors.map(([i, j]) => [head + j, head + i]));
  for (let i = 0; i < head; i++) same.set(i, i);
  for (let i = 1; i <= tail; i++) same.set(news.length - i, olds.length - i);

  const stops = [...same.entries()].sort(([a], [b]) => a - b);
  let next = 0;
  let ahead = 0;
  return news.map((item, j) => {
    const old = same.get(j);
    if (old !== undefined) {
      next = old + 1;
      ahead++;
      return { item, from: olds[old], isSame: true };
    }
    const stop = stops[ahead]?.[1] ?? olds.length;
    const from = next < stop ? olds[next++] : (olds[next - 1] ?? olds[next]);
    return { item, from, isSame: false };
  });
}

/** @typedef {(what: string) => void} Lose is told what of a text cannot be written */

/**
 * @param {Xml} look
 * @param {string} name
 * @param {string | undefined} value
 */
const setOn = (look, name, value) => look.set(look.root, { [name]: value });

/** @param {boolean | undefined} value */
const flag = (value) => (value === undefined ? undefined : String(Number(value)));

/**
 * How to write each property of a run but its text.
 *
 * @type {Record<string, (look: Xml, run: Run, links: Links, lose: Lose) => void>}
 */
const WRITE = {
  bold: (look, { bold }) => setOn(look, 'b', flag(bold)),
  italic: (look, { italic }) => setOn(look, 'i', flag(italic)),
  underline: (look, { underline }) =>
    setOn(look, 'u', underline === undefined ? undefined : underline ? 'sng' : 'none'),
  size: (look, { size }) =>
    setOn(look, 'sz', size === undefined ? undefined : String(Math.round(size * 50))),
  color(look, { color }, _, lose) {
    const xml = colorXml(color);
    if (color !== undefined && !xml) return lose(`the colour ${color}`);
    look.put(look.root, FILLS, xml ? `<a:solidFill>${xml}</a:solidFill>` : '', LOOK);
  },
  font(look, { font }) {
    const xml = font === undefined ? '' : `<a:latin typeface="${written(font)}"/>`;
    look.put(look.root, ['latin'], xml, LOOK);
  },
  link(look, { link }, links, lose) {
    const to = link === undefined ? undefined : links.write(link);
    if (link !== undefined && !to) return lose(`the link ${link}`);
    const action = to?.action ? ` action="${to.action}"` : '';
    const click = to ? `<a:hlinkClick r:id="${to.id}"${action}/>` : '';
    look.put(look.root, ['hlinkClick'], click, LOOK);
  },
};

/**
 * The names of the properties in which two objects differ.
 *
 * @param {Record<string, any>} a
 * @param {Record<string, any>} b
 */
export const changed = (a, b) =>
  [...new Set([...Object.keys(a), ...Object.keys(b)])].filter((name) => !same(a[name], b[name]));

/**
 * @param {Xml} xml
 * @param {ReadRun | undefined} from
 * @param {Run} run
 * @param {Links} links
 * @param {Lose} lose
 * @returns {string} the look of a run, or nothing if it has none of its own
 */
function writeLook(xml, from, run, links, lose) {
  const old = from && child(from.first, 'rPr');
  const look = new Xml(old ? xml.slice(old) : '<a:rPr/>', from?.first.scope ?? xml.scope);
  look.set(look.root, { err: undefined });
  for (const name of changed(from?.run ?? {}, run)) {
    const write = own(WRITE, name);
    if (write) write(look, run, links, lose);
    else if (!Object.hasOwn(RUN, name)) lose(`${name} of a text`);
  }
  if (look.text === '<a:rPr/>') return '';
  return from ? declared(look.text, from.first.scope, from.first.parent?.scope ?? {}) : look.text;
}

/**
 * @param {Xml} xml
 * @param {ReadRun | undefined} from
 * @param {Run} run
 * @param {Links} links
 * @param {Lose} lose
 */
function writeRun(xml, from, run, links, lose) {
  const look = writeLook(xml, from, run, links, lose);
  if (!isWritten(run.text.replaceAll(SOFT_BREAK, ''))) lose('characters that no file can hold');
  const text = (/** @type {string} */ value) => `<a:t>${written(value)}</a:t>`;
  const there = from?.first.parent?.scope ?? xml.scope;
  if (run.field !== undefined) {
    const id = from?.first.attributes.id ?? FIELD_ID;
    const para = from?.first.local === 'fld' ? child(from.first, 'pPr') : undefined;
    const kept = from && para ? declared(xml.slice(para), from.first.scope, there) : '';
    const inside = `${look}${kept}${text(run.text)}`;
    return fitted(
      `<a:fld id="${written(id)}" type="${written(run.field)}">${inside}</a:fld>`,
      there,
    );
  }
  const pieces = run.text.replaceAll(SOFT_BREAK, '\n').split(/(\n)/).filter(Boolean);
  return (pieces.length > 0 ? pieces : [''])
    .map((piece) =>
      fitted(piece === '\n' ? `<a:br>${look}</a:br>` : `<a:r>${look}${text(piece)}</a:r>`, there),
    )
    .join('');
}

/**
 * @param {Xml} xml
 * @param {ReadPara | undefined} from
 * @param {Para} para
 * @param {Record<string, string>} scope
 * @param {Lose} lose
 * @returns {string} what is set for the whole paragraph, or nothing
 */
function writeHead(xml, from, para, scope, lose) {
  const old = from && child(from.element, 'pPr');
  const head = new Xml(old ? xml.slice(old) : '<a:pPr/>', scope);
  for (const name of changed(from?.para ?? {}, para)) {
    if (name === 'level') setOn(head, 'lvl', para.level ? String(para.level) : undefined);
    else if (name === 'align') setOn(head, 'algn', para.align && ALIGN[para.align]);
    else if (name !== 'runs') lose(`${name} of a paragraph`);
  }
  return head.text === '<a:pPr/>' ? '' : fitted(head.text, scope);
}

/**
 * @param {Xml} xml
 * @param {ReadPara | undefined} from
 * @param {Para} para
 * @param {Links} links
 * @param {Lose} lose
 */
function writePara(xml, from, para, links, lose) {
  const end = from && child(from.element, 'endParaRPr');
  const scope = from?.element.scope ?? xml.scope;
  const runs = pair(from?.runs ?? [], para.runs, (a, b) => same(a.run, b)).map((each) =>
    each.isSame && each.from
      ? xml.slice(each.from)
      : writeRun(xml, each.from, each.item, links, lose),
  );
  const start = writeHead(xml, from, para, scope, lose);
  const inside = `${start}${runs.join('')}${end ? xml.slice(end) : ''}`;
  if (!from) return fitted(`<a:p>${inside}</a:p>`, scope);
  const { prefix, local } = from.element;
  const tag = xml.tag(from.element, {}).replace(/\s*\/>$/, '>');
  return `${tag}${inside}</${prefix}${local}>`;
}

/**
 * Changes the paragraphs of a text. One that stays the same keeps its bytes, and
 * a changed one keeps what a deck does not know of it, such as its bullet.
 *
 * @param {Xml} xml
 * @param {Element} body
 * @param {Para[]} paras
 * @param {Links} links
 * @param {Lose} lose
 */
export function writeParas(xml, body, paras, links, lose) {
  const piece = new Xml(xml.slice(body), body.scope);
  const elements = parasIn(piece.root);
  const olds = elements.map((element) => readPara(piece, element, links));
  const news = pair(olds, paras, (a, b) => same(a.para, b)).map(({ item, from, isSame }) =>
    isSame && from ? piece.slice(from.element) : writePara(piece, from, item, links, lose),
  );
  const start = elements[0]?.start ?? piece.root.innerEnd;
  const end = elements.at(-1)?.end ?? piece.root.innerEnd;
  piece.replace({ start, end }, news.join('') || fitted('<a:p/>', body.scope));
  xml.replace(body, piece.text);
}
