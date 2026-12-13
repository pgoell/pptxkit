import { decode, encode, tagsOf } from './tags.js';

export { append, cut, encode, firstTag, tagsOf } from './tags.js';

/**
 * @typedef {object} Element an element with its place in the text it was read from
 * @property {string} local the name without the prefix
 * @property {string} prefix with its colon, or empty
 * @property {Record<string, string>} attributes
 * @property {Record<string, string>} scope the namespaces that are declared here, by prefix
 * @property {number} start
 * @property {number} inner where its content starts; its end if it is written as `<a/>`
 * @property {number} innerEnd
 * @property {number} end
 * @property {Element | undefined} parent
 * @property {Element[]} children
 */

/** The namespaces that new XML uses, by prefix. */
export const NAMESPACES = {
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  p: 'http://schemas.openxmlformats.org/presentationml/2006/main',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
};

/**
 * @param {Record<string, string>} scope
 * @param {Record<string, string>} attributes
 */
function scopeIn(scope, attributes) {
  const own = Object.entries(attributes).filter(([name]) => /^xmlns(:|$)/.test(name));
  if (own.length === 0) return scope;
  return { ...scope, ...Object.fromEntries(own.map(([name, uri]) => [name.slice(6), uri])) };
}

/**
 * @param {string} xml
 * @param {Record<string, string>} scope
 */
function parse(xml, scope) {
  /** @type {Element | undefined} */
  let root;
  /** @type {Element | undefined} */
  let open;
  for (const { kind, local, prefix, attributes, start, end } of tagsOf(xml)) {
    if (kind === 'close') {
      if (open?.local !== local || open.prefix !== prefix)
        throw new Error(`XML with a </${prefix}${local}> that closes nothing`);
      open.innerEnd = start;
      open.end = end;
      open = open.parent;
      continue;
    }
    if (root && !open) throw new Error('XML with two root elements');
    /** @type {Element} */
    const element = {
      local,
      prefix,
      attributes,
      scope: scopeIn(open?.scope ?? scope, attributes),
      start,
      inner: end,
      innerEnd: end,
      end,
      parent: open,
      children: [],
    };
    open?.children.push(element);
    root ??= element;
    if (kind === 'open') open = element;
  }
  if (!root || open) throw new Error('XML that ends too early');
  return root;
}

/**
 * The first element on a path of names, seen from `element`.
 *
 * @param {Element | undefined} element
 * @param {string[]} path
 */
export function child(element, ...path) {
  let found = element;
  for (const name of path) found = found?.children.find(({ local }) => local === name);
  return found;
}

/**
 * An element and all elements in it, in the order of the text.
 *
 * @param {Element | undefined} element
 * @returns {Generator<Element, void, undefined>}
 */
export function* walk(element) {
  const left = element ? [element] : [];
  for (let next = left.pop(); next; next = left.pop()) {
    yield next;
    for (let i = next.children.length - 1; i >= 0; i--)
      left.push(/** @type {Element} */ (next.children[i]));
  }
}

const NEVER = /[^\t\n\r\x20-￿]|[￾￿]/;

/** @param {string} text whether XML can hold all of it */
export const isWritten = (text) => text.isWellFormed() && !NEVER.test(text);

/**
 * Text as XML may hold it: without the characters that no XML may hold.
 *
 * @param {string} text
 */
export const written = (text) => encode(text.toWellFormed().replace(new RegExp(NEVER, 'g'), ''));

/**
 * @param {string} tag
 * @param {string} name
 * @param {string | undefined} value
 */
function withAttribute(tag, name, value) {
  const old = [...tag.matchAll(/\s+([^\s=]+)\s*=\s*(?:"[^"]*"|'[^']*')/g)].find(
    (found) => found[1] === name,
  );
  const text = written(value ?? '').replace(/[\t\n\r]/g, (space) => `&#${space.charCodeAt(0)};`);
  const now = value === undefined ? '' : ` ${name}="${text}"`;
  const at = old?.index ?? /\s*\/?>$/.exec(tag)?.index ?? 0;
  return tag.slice(0, at) + now + tag.slice(at + (old?.[0].length ?? 0));
}

/**
 * An XML text that is changed by splicing, so that all else keeps its bytes.
 * After a change, look elements up again: those from before are out of date.
 */
export class Xml {
  /**
   * @param {string} text
   * @param {Record<string, string>} [scope] the namespaces declared around it, for a piece of a file
   */
  constructor(text, scope = {}) {
    this.text = text;
    this.scope = scope;
    this.root = parse(text, scope);
  }

  /** @param {{ start: number, end: number }} place */
  slice = ({ start, end }) => this.text.slice(start, end);

  /**
   * @param {{ start: number, end: number }} place
   * @param {string} by
   */
  replace({ start, end }, by) {
    this.text = this.text.slice(0, start) + by + this.text.slice(end);
    this.root = parse(this.text, this.scope);
  }

  /**
   * Several changes at once, none of which overlap. One that only adds goes before
   * one that starts at the same place.
   *
   * @param {{ start: number, end: number, by: string }[]} changes
   */
  splice(changes) {
    const pieces = [];
    let at = 0;
    for (const { start, end, by } of changes.toSorted(
      (a, b) => a.start - b.start || a.end - b.end,
    )) {
      pieces.push(this.text.slice(at, start), by);
      at = end;
    }
    const text = pieces.join('') + this.text.slice(at);
    this.text = text;
    this.root = parse(text, this.scope);
  }

  /**
   * An element's first tag with other attributes.
   *
   * @param {Element} element
   * @param {Record<string, string | undefined>} attributes undefined takes one away
   */
  tag({ start, inner }, attributes) {
    let tag = this.text.slice(start, inner);
    for (const [name, value] of Object.entries(attributes)) tag = withAttribute(tag, name, value);
    return tag;
  }

  /**
   * @param {Element} element
   * @param {Record<string, string | undefined>} attributes undefined takes one away
   */
  set(element, attributes) {
    this.replace({ start: element.start, end: element.inner }, this.tag(element, attributes));
  }

  /**
   * Puts a child in the place of the first one named in `names`. If there is
   * none, it goes where `order` wants it: Office refuses children in another order.
   *
   * @param {Element} element
   * @param {string[]} names
   * @param {string} xml one new element, or nothing to take the child away
   * @param {string[]} order the names of all children, in the order of the schema
   */
  put(element, names, xml, order) {
    const by = xml && fitted(xml, element.scope);
    const old = element.children.find(({ local }) => names.includes(local));
    if (old) return this.replace(old, by);
    if (!by) return;
    const tag = this.text.slice(element.start, element.inner);
    if (element.inner === element.end && tag.endsWith('/>')) {
      const { prefix, local } = element;
      return this.replace(element, `${tag.replace(/\s*\/>$/, '>')}${by}</${prefix}${local}>`);
    }
    const rank = order.indexOf(names[0] ?? '');
    const before = element.children.findLast(({ local }) => {
      const its = order.indexOf(local);
      return its >= 0 && its <= rank;
    });
    const start = before?.end ?? element.inner;
    this.replace({ start, end: start }, by);
  }

  /** @param {Element} element */
  textIn({ inner, innerEnd }) {
    return this.text
      .slice(inner, innerEnd)
      .replaceAll('\r\n', '\n')
      .split(/(<!\[CDATA\[[\s\S]*?\]\]>|<!--[\s\S]*?-->)/)
      .map((piece) =>
        piece.startsWith('<![CDATA[')
          ? piece.slice(9, -3)
          : decode(piece.replace(/<!--[\s\S]*?-->|<[^>]*>/g, '')),
      )
      .join('');
  }
}

/**
 * A piece of XML with the namespaces it needs, for a place that lacks them.
 *
 * @param {string} xml one element
 * @param {Record<string, string>} wanted
 * @param {Record<string, string>} there what is declared at its new place
 */
export function declared(xml, wanted, there) {
  const { root } = new Xml(xml, wanted);
  const used = new Set();
  for (const { prefix, attributes } of walk(root)) {
    used.add(prefix.slice(0, -1));
    for (const name of attributes.Requires?.split(/\s+/) ?? []) used.add(name);
    for (const name of Object.keys(attributes))
      if (name.includes(':')) used.add(name.split(':')[0]);
  }
  const missing = [...used].filter(
    (name) =>
      wanted[name] !== undefined &&
      wanted[name] !== there[name] &&
      root.attributes[name ? `xmlns:${name}` : 'xmlns'] === undefined,
  );
  const names = missing.map(
    (name) => ` xmlns${name && `:${name}`}="${written(wanted[name] ?? '')}"`,
  );
  const at = 1 + root.prefix.length + root.local.length;
  return xml.slice(0, at) + names.join('') + xml.slice(at);
}

/**
 * New XML for a place in a file, where our prefixes may mean nothing or something else.
 *
 * @param {string} xml one element
 * @param {Record<string, string>} there what is declared at its new place
 */
export const fitted = (xml, there) =>
  Object.entries(NAMESPACES).every(([name, uri]) => there[name] === uri)
    ? xml
    : declared(xml, NAMESPACES, there);
