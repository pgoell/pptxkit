import { append, cut, firstTag, tagsOf } from '../xml/index.js';
import { nameKey, pack, readZip, unpack, writeZip } from './zip.js';

/**
 * @typedef {object} Link
 * @property {string} id
 * @property {string} type a relationship type, such as `http://.../relationships/slide`
 * @property {string} target as it is written in the file
 * @property {boolean} external true for a link out of the file, such as a web address
 * @property {string} [part] the part it points to, if the file has it
 */

const TYPES = '[Content_Types].xml';
const RELATIONSHIPS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const LINKS_TYPE = 'application/vnd.openxmlformats-package.relationships+xml';
/** Where macOS puts its own copy of every file it zips, also of the links files. */
const MAC_COPY = '__MACOSX/';
const GIBIBYTE = 2 ** 30;
const MAX_INDEXES = 2 ** 24;

/** @param {Uint8Array} bytes */
const decodeText = (bytes) =>
  new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(bytes);

/** @param {string} name */
const folderOf = (name) => name.slice(0, name.lastIndexOf('/') + 1);

/** @param {string} name the part, or '' for the file itself */
const linksName = (name) => `${folderOf(name)}_rels/${name.slice(folderOf(name).length)}.rels`;

/** @param {string} name */
const extensionOf = (name) => /\.([^./]*)$/.exec(name)?.[1]?.toLowerCase();

/** @param {string} name */
const isPart = (name) =>
  nameKey(name) !== nameKey(TYPES) &&
  !name.startsWith(MAC_COPY) &&
  !name.endsWith('/') &&
  !/(^|\/)_rels\/[^/]*\.rels$/i.test(name);

/**
 * @param {string} from
 * @param {string} target
 */
function resolve(from, target) {
  const path = target.replace(/[?#].*$/, '');
  if (!path) return from;
  const full = path.startsWith('/') ? path.slice(1) : folderOf(from) + path;
  /** @type {string[]} */
  const out = [];
  for (const step of full.split('/')) {
    if (step === '..' && out.pop() === undefined) return undefined;
    if (step !== '..' && step !== '.') out.push(step);
  }
  return out.join('/');
}

/**
 * @param {string} from
 * @param {string} to
 */
function relative(from, to) {
  const base = folderOf(from).split('/').slice(0, -1);
  const path = to.split('/');
  let shared = 0;
  while (shared < base.length && base[shared] === path[shared]) shared++;
  return '../'.repeat(base.length - shared) + path.slice(shared).join('/');
}

/**
 * A name as the indexes write it: an address, so without spaces, letters
 * outside ASCII, or characters that mean something there.
 *
 * @param {string} name
 */
function asAddress(name) {
  const escapesPercent = nameKey(name) === name.toLowerCase();
  const literal = escapesPercent ? name.replaceAll('%', '%25') : name;
  return literal.replace(/[^\x21-\x7e]+|[#?]/g, encodeURIComponent);
}

/**
 * Opens a `.pptx`, or any file of that family, as its parts. A part that nobody
 * changes is saved with the bytes it came with.
 *
 * Throws on a file that is no zip, that has an entry name pointing outside its
 * folder, or that unpacks to more than `maxUnpacked` bytes.
 *
 * @param {Uint8Array} file
 * @param {{ maxUnpacked?: number }} [options] `maxUnpacked` is 1 GiB if left out
 */
export async function openPackage(file, { maxUnpacked = GIBIBYTE } = {}) {
  const original = new Uint8Array(file);
  const entries = readZip(original, maxUnpacked);
  /** @type {Map<string, Uint8Array>} */
  const changed = new Map();
  let touched = false;
  /** @type {Map<string, string>} */
  const names = new Map();
  for (const name of entries.keys()) names.set(nameKey(name), name);

  /** @param {string} name */
  const find = (name) => names.get(nameKey(name));

  /** @param {string} name */
  function findPart(name) {
    const found = find(name);
    return found && isPart(found) ? found : undefined;
  }

  /** @param {string} name */
  function mustHave(name) {
    const found = findPart(name);
    if (!found) throw new Error(`No part ${JSON.stringify(name)}`);
    return found;
  }

  /**
   * @param {string} name the name of an entry
   * @returns {Promise<Uint8Array>}
   */
  async function read(name) {
    const content = changed.get(name);
    if (content) return content.slice();
    return unpack(name, /** @type {import('./zip.js').Entry} */ (entries.get(name)));
  }

  /**
   * @param {string} name
   * @param {string | Uint8Array} content
   */
  function put(name, content) {
    touched = true;
    names.set(nameKey(name), name);
    changed.set(
      name,
      typeof content === 'string' ? new TextEncoder().encode(content) : new Uint8Array(content),
    );
  }

  /** @type {Map<string, string>} */
  const indexes = new Map();
  let indexSize = 0;
  for (const [name, { size }] of entries) {
    if (isPart(name) || name.endsWith('/') || name.startsWith(MAC_COPY)) continue;
    indexSize += size;
    if (indexSize > MAX_INDEXES)
      throw new Error(`The lists of links and types pass ${MAX_INDEXES} bytes`);
    try {
      const text = decodeText(await read(name));
      firstTag(text, () => false);
      indexes.set(nameKey(name), text);
    } catch (cause) {
      throw new Error(`Cannot read ${JSON.stringify(name)}`, { cause });
    }
  }
  if (!indexes.has(nameKey(TYPES))) throw new Error(`Not a .pptx: it has no ${TYPES}`);

  /** @param {string} name */
  const index = (name) => indexes.get(nameKey(name)) ?? '';

  /**
   * @param {string} name
   * @param {string} text
   */
  function setIndex(name, text) {
    indexes.set(nameKey(name), text);
    put(find(name) ?? name, text);
  }

  /** @param {string} name */
  const ownType = (name) =>
    firstTag(
      index(TYPES),
      ({ local, attributes }) =>
        local === 'Override' && nameKey(attributes.PartName ?? '') === nameKey(`/${name}`),
    );

  /** @param {string} name */
  function typeOf(name) {
    const extension = extensionOf(name);
    const tag =
      ownType(name) ??
      firstTag(
        index(TYPES),
        ({ local, attributes }) =>
          local === 'Default' && attributes.Extension?.toLowerCase() === extension,
      );
    return tag?.attributes.ContentType;
  }

  /**
   * Declares a part's type. The first picture of a kind declares it for all of
   * its kind, as Office does.
   *
   * @param {string} name
   * @param {string} contentType
   */
  function setType(name, contentType) {
    const extension = extensionOf(name);
    const known = typeOf(name);
    if (known === contentType) return;
    const isKind = !known && extension && contentType.startsWith('image/');
    const [local, key] = isKind
      ? ['Default', { Extension: extension }]
      : ['Override', { PartName: `/${asAddress(name)}` }];
    setIndex(TYPES, append(index(TYPES), local, { ...key, ContentType: contentType }));
  }

  /**
   * Forgets a part, its links, and the content types of both.
   *
   * @param {string} name
   */
  function forget(name) {
    for (const each of [name, linksName(name)]) {
      for (let tag = ownType(each); tag; tag = ownType(each))
        setIndex(TYPES, cut(index(TYPES), tag));
      const found = find(each);
      indexes.delete(nameKey(each));
      if (!found) continue;
      touched = true;
      names.delete(nameKey(each));
      entries.delete(found);
      changed.delete(found);
    }
  }

  /** @param {string} name */
  const linkTags = (name) =>
    [...tagsOf(index(linksName(name)))].filter(
      (tag) => tag.local === 'Relationship' && tag.kind !== 'close',
    );

  /**
   * @param {string} from
   * @param {string} id
   * @param {string} part
   */
  function retarget(from, id, part) {
    const tag = linkTags(from).find(({ attributes }) => attributes.Id === id);
    if (!tag) return;
    const Target = asAddress(relative(from, part));
    const rest = cut(index(linksName(from)), tag);
    setIndex(linksName(from), append(rest, 'Relationship', { ...tag.attributes, Target }));
  }

  /**
   * A copy of a part under a new name in the same folder, with copies of the
   * parts it links to.
   *
   * @param {string} name
   * @param {(link: Link) => boolean} isShared whether the copy may link to the same part
   * @param {Map<string, string>} copies
   * @returns {Promise<string>}
   */
  async function copy(name, isShared, copies) {
    const known = copies.get(name);
    if (known) return known;
    const bytes = await read(name);
    const fresh = freeName(name);
    copies.set(name, fresh);
    setType(fresh, typeOf(name) ?? 'application/octet-stream');
    put(fresh, bytes);
    const list = index(linksName(name));
    if (!list) return fresh;
    if (typeOf(linksName(fresh)) !== LINKS_TYPE) setType(linksName(fresh), LINKS_TYPE);
    setIndex(linksName(fresh), list);
    for (const { id, part, ...link } of linksOf(name)) {
      if (part && !isShared({ id, part, ...link }))
        retarget(fresh, id, await copy(part, isShared, copies));
    }
    return fresh;
  }

  /**
   * Whether a part has this name, or lies where a part of this name would be.
   *
   * @param {string} name
   */
  function isTaken(name) {
    const key = nameKey(name);
    return [...names.keys()].some(
      (other) => other === key || other.startsWith(`${key}/`) || key.startsWith(`${other}/`),
    );
  }

  /**
   * A name like this one that no part has yet: `slide7.xml` for `slide1.xml`. It
   * is in another folder if a part has the name of this one's.
   *
   * @param {string} name
   */
  function freeName(name) {
    const isBlocked = (/** @type {string} */ path) =>
      [...names.keys()].some((other) => nameKey(path).startsWith(`${other}/`));
    let path = name;
    while (isBlocked(path)) path = `_${path}`;
    const [, stem = path, end = ''] = /^(.*?)\d*(\.[^./]*)?$/.exec(path) ?? [];
    let number = 1;
    while (isTaken(`${stem}${number}${end}`)) number++;
    return `${stem}${number}${end}`;
  }

  /**
   * @param {string} from
   * @returns {Link[]}
   */
  const linksOf = (from) =>
    linkTags(from).map(({ attributes: { Id = '', Type = '', Target = '', TargetMode } }) => {
      const external = TargetMode === 'External';
      const part = external ? undefined : findPart(resolve(from, Target) ?? '');
      return { id: Id, type: Type, target: Target, external, ...(part && { part }) };
    });

  return {
    /** The names of all parts, such as `ppt/slides/slide1.xml`, in the order of the file. */
    parts: () => [...names.values()].filter(isPart),

    /** @param {string} name */
    read: async (name) => read(mustHave(name)),

    /**
     * The part as text. Written back unchanged it gives the same bytes. Throws if
     * the part is not UTF-8.
     *
     * @param {string} name
     */
    text: async (name) => decodeText(await read(mustHave(name))),

    /**
     * Replaces what a part holds.
     *
     * @param {string} name
     * @param {string | Uint8Array} content
     */
    write: (name, content) => put(mustHave(name), content),

    /**
     * @param {string} name
     * @param {string | Uint8Array} content
     * @param {string} contentType such as `image/png`
     */
    add(name, content, contentType) {
      if (!name || !isPart(name) || resolve('', name) !== name || /[\\\0:?#]|\/\/|^\//.test(name)) {
        throw new Error(`Not a part name: ${JSON.stringify(name)}`);
      }
      if (find(name)) throw new Error(`There already is a part ${JSON.stringify(name)}`);
      if (isTaken(name))
        throw new Error(`A part cannot lie inside another: ${JSON.stringify(name)}`);
      forget(name);
      setType(name, contentType);
      put(name, content);
    },

    /**
     * Removes a part, its content type and its own links. Links from other parts
     * to it stay: unlink those too.
     *
     * @param {string} name
     */
    remove: (name) => forget(mustHave(name)),

    /**
     * @param {string} name
     * @returns {string | undefined}
     */
    contentType: (name) => typeOf(mustHave(name)),

    /**
     * What a part links to. `''` stands for the file itself.
     *
     * @param {string} name
     * @returns {Link[]}
     */
    links: (name) => linksOf(name && mustHave(name)),

    freeName,

    /**
     * Copies a part under a new name, with its links and the parts they lead to,
     * and returns the name. Nothing links to the copy yet.
     *
     * @param {string} name
     * @param {(link: Link) => boolean} isShared whether the copy may link to the same part
     */
    copy: (name, isShared) => copy(mustHave(name), isShared, new Map()),

    /**
     * Links a part to another one, or to a web address, and returns the link's id.
     *
     * @param {string} name
     * @param {string} type
     * @param {{ part: string } | { address: string }} to
     */
    link(name, type, to) {
      const from = name && mustHave(name);
      const used = new Set(linkTags(from).map((tag) => tag.attributes.Id));
      let next = used.size + 1;
      while (used.has(`rId${next}`)) next++;
      const id = `rId${next}`;
      /** @type {Record<string, string>} */
      const target =
        'part' in to
          ? { Target: asAddress(relative(from, mustHave(to.part))) }
          : { Target: to.address, TargetMode: 'External' };
      const file = linksName(from);
      const before =
        index(file) ||
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="${RELATIONSHIPS}"/>`;
      if (typeOf(file) !== LINKS_TYPE) setType(file, LINKS_TYPE);
      setIndex(file, append(before, 'Relationship', { Id: id, Type: type, ...target }));
      return id;
    },

    /**
     * @param {string} name
     * @param {string} id
     */
    unlink(name, id) {
      const from = name && mustHave(name);
      const tag = linkTags(from).find(({ attributes }) => attributes.Id === id);
      if (!tag) throw new Error(`No link ${JSON.stringify(id)} from ${JSON.stringify(name)}`);
      setIndex(linksName(from), cut(index(linksName(from)), tag));
    },

    /** @returns {Promise<Uint8Array>} */
    async save() {
      if (!touched) return original.slice();
      const out = [...names.values()].map((name) => {
        const content = changed.get(name);
        const entry = entries.get(name);
        return content || !entry ? pack(name, content ?? new Uint8Array(), entry) : entry;
      });
      return writeZip(await Promise.all(out));
    },
  };
}

/** @typedef {Awaited<ReturnType<typeof openPackage>>} Package */
