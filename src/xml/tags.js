/**
 * @typedef {object} Tag
 * @property {'open' | 'close' | 'empty'} kind
 * @property {string} prefix with its colon, or empty
 * @property {string} local the name without the prefix
 * @property {Record<string, string>} attributes
 * @property {number} start
 * @property {number} end
 */

const TOKEN =
  /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<(\/?)([^\s<>/=!?:"']+:)?([^\s<>/=!?:"']+)((?:\s+[^\s<>/="']+\s*=\s*(?:"[^"<]*"|'[^'<]*'))*)\s*(\/?)>/y;
const ATTRIBUTE = /([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
const ENTITIES = new Map([
  ['amp', '&'],
  ['lt', '<'],
  ['gt', '>'],
  ['quot', '"'],
  ['apos', "'"],
]);

/** @param {string} text */
export const decode = (text) =>
  !text.includes('&')
    ? text
    : text.replace(/&(?:#x([\da-f]+)|#(\d+)|(\w+));/gi, (whole, hex, decimal, name) => {
        if (name) return ENTITIES.get(name) ?? whole;
        return String.fromCodePoint(hex ? Number.parseInt(hex, 16) : Number(decimal));
      });

/** @param {string} text */
export const encode = (text) => text.replace(/[&<>"]/g, (c) => `&#${c.charCodeAt(0)};`);

/**
 * The tags of an XML text with their place in it, so that a change can splice
 * the text and leave the rest alone. A document type is refused: it can declare
 * entities that expand without end or fetch a file.
 *
 * @param {string} xml
 * @returns {Generator<Tag, void, undefined>}
 */
export function* tagsOf(xml) {
  for (let at = xml.indexOf('<'), next = 0; at >= 0; at = xml.indexOf('<', next)) {
    TOKEN.lastIndex = at;
    const match = TOKEN.exec(xml);
    if (!match)
      throw new Error(`XML that cannot be read: ${JSON.stringify(xml.slice(at, at + 40))}`);
    const [{ length }, slash, prefix = '', local, list = '', empty] = match;
    next = at + length;
    if (!local) continue;
    /** @type {Record<string, string>} */
    const attributes = {};
    for (const [, name = '', double, single] of list.matchAll(ATTRIBUTE)) {
      attributes[name] = decode(double ?? single ?? '');
    }
    const kind = slash ? 'close' : empty ? 'empty' : 'open';
    yield { kind, prefix, local, attributes, start: at, end: next };
  }
}

/**
 * @param {string} xml
 * @param {(tag: Tag) => boolean} matches
 */
export function firstTag(xml, matches) {
  for (const tag of tagsOf(xml)) if (matches(tag)) return tag;
  return undefined;
}

/**
 * Puts an empty element last in the root element.
 *
 * @param {string} xml
 * @param {string} local
 * @param {Record<string, string>} attributes
 */
export function append(xml, local, attributes) {
  /** @type {Tag | undefined} */
  let root;
  /** @type {Tag | undefined} */
  let last;
  for (const tag of tagsOf(xml)) {
    root ??= tag;
    last = tag;
  }
  if (!root || !last || last.kind === 'open') throw new Error('XML without a root element');
  const list = Object.entries(attributes).map(([name, value]) => ` ${name}="${encode(value)}"`);
  const element = `<${root.prefix}${local}${list.join('')}/>`;
  if (root.kind === 'empty') {
    const open = xml.slice(root.start, root.end).replace(/\s*\/>$/, '>');
    return `${xml.slice(0, root.start)}${open}${element}</${root.prefix}${root.local}>${xml.slice(root.end)}`;
  }
  return xml.slice(0, last.start) + element + xml.slice(last.start);
}

/**
 * @param {string} xml
 * @param {Tag} tag a tag of `xml` with no element inside
 */
export function cut(xml, tag) {
  const last = tag.kind === 'empty' ? tag : firstTag(xml, ({ start }) => start > tag.start);
  return xml.slice(0, tag.start) + xml.slice((last ?? tag).end);
}
