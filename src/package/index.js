import { append, cut, tagsOf } from './xml.js';
import { pack, readZip, unpack, writeZip } from './zip.js';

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
const GIBIBYTE = 2 ** 30;

/** @param {Uint8Array} bytes */
const decodeText = (bytes) =>
  new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(bytes);

/** @param {string} name */
const folderOf = (name) => name.slice(0, name.lastIndexOf('/') + 1);

/** @param {string} name the part, or '' for the file itself */
const linksName = (name) => `${folderOf(name)}_rels/${name.slice(folderOf(name).length)}.rels`;

/** @param {string} name */
const isPart = (name) =>
  name !== TYPES && !name.endsWith('/') && !/(^|\/)_rels\/[^/]*\.rels$/i.test(name);

/**
 * @param {string} from
 * @param {string} target
 */
function resolve(from, target) {
  const path = target.replace(/[?#].*$/, '');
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
  const entries = readZip(file, maxUnpacked);
  /** @type {Map<string, Uint8Array>} */
  const changed = new Map();
  let touched = false;
  /** @type {Map<string, string>} */
  const names = new Map();
  for (const name of entries.keys()) names.set(name.toLowerCase(), name);

  /** @param {string} name */
  const find = (name) => names.get(name.toLowerCase());

  /** @param {string} name */
  async function read(name) {
    const entry = entries.get(name);
    return changed.get(name)?.slice() ?? (entry && unpack(name, entry));
  }

  /**
   * @param {string} name
   * @param {string | Uint8Array} content
   */
  function put(name, content) {
    touched = true;
    names.set(name.toLowerCase(), name);
    changed.set(
      name,
      typeof content === 'string' ? new TextEncoder().encode(content) : content.slice(),
    );
  }

  /** @param {string} name */
  function drop(name) {
    touched = true;
    names.delete(name.toLowerCase());
    entries.delete(name);
    changed.delete(name);
  }

  /** @type {Map<string, string>} */
  const indexes = new Map();
  for (const name of entries.keys()) {
    if (isPart(name) || name.endsWith('/')) continue;
    try {
      const text = decodeText(/** @type {Uint8Array} */ (await read(name)));
      tagsOf(text);
      indexes.set(name.toLowerCase(), text);
    } catch (cause) {
      throw new Error(`Cannot read ${JSON.stringify(name)}`, { cause });
    }
  }
  if (!indexes.has(TYPES.toLowerCase())) throw new Error(`Not a .pptx: it has no ${TYPES}`);

  /** @param {string} name */
  const index = (name) => indexes.get(name.toLowerCase()) ?? '';

  /**
   * @param {string} name
   * @param {string} text
   */
  function setIndex(name, text) {
    indexes.set(name.toLowerCase(), text);
    put(find(name) ?? name, text);
  }

  /** @param {string} name */
  function mustHave(name) {
    const found = isPart(name) ? find(name) : undefined;
    if (!found) throw new Error(`No part ${JSON.stringify(name)}`);
    return found;
  }

  /** @param {string} name */
  const typeTags = (name) =>
    tagsOf(index(TYPES)).filter(
      ({ local, attributes }) =>
        local === 'Override' && attributes.PartName?.toLowerCase() === `/${name}`.toLowerCase(),
    );

  /** @param {string} name */
  const linkTags = (name) =>
    tagsOf(index(linksName(name))).filter(
      (tag) => tag.local === 'Relationship' && tag.kind !== 'close',
    );

  return {
    /** The names of all parts, such as `ppt/slides/slide1.xml`, in the order of the file. */
    parts: () => [...names.values()].filter(isPart),

    /**
     * @param {string} name
     * @returns {Promise<Uint8Array>}
     */
    read: async (name) => /** @type {Uint8Array} */ (await read(mustHave(name))),

    /**
     * The part as text. Written back unchanged it gives the same bytes. Throws if
     * the part is not UTF-8.
     *
     * @param {string} name
     */
    text: async (name) => decodeText(/** @type {Uint8Array} */ (await read(mustHave(name)))),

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
      setIndex(
        TYPES,
        append(index(TYPES), 'Override', { PartName: `/${name}`, ContentType: contentType }),
      );
      put(name, content);
    },

    /**
     * Removes a part, its content type and its own links. Links from other parts
     * to it stay: unlink those too.
     *
     * @param {string} name
     */
    remove(name) {
      const found = mustHave(name);
      for (let [tag] = typeTags(found); tag; [tag] = typeTags(found)) {
        setIndex(TYPES, cut(index(TYPES), tag));
      }
      const links = find(linksName(found));
      if (links) drop(links);
      indexes.delete(linksName(found).toLowerCase());
      drop(found);
    },

    /**
     * @param {string} name
     * @returns {string | undefined}
     */
    contentType(name) {
      const found = mustHave(name);
      const own = typeTags(found)[0]?.attributes.ContentType;
      const extension = /\.([^./]*)$/.exec(found)?.[1]?.toLowerCase();
      const byExtension = tagsOf(index(TYPES)).find(
        ({ local, attributes }) =>
          local === 'Default' && attributes.Extension?.toLowerCase() === extension,
      );
      return own ?? byExtension?.attributes.ContentType;
    },

    /**
     * What a part links to. `''` stands for the file itself.
     *
     * @param {string} name
     * @returns {Link[]}
     */
    links(name) {
      const from = name && mustHave(name);
      return linkTags(from).map(
        ({ attributes: { Id = '', Type = '', Target = '', TargetMode } }) => {
          const external = TargetMode === 'External';
          const part = external ? undefined : find(resolve(from, Target) ?? '');
          return { id: Id, type: Type, target: Target, external, ...(part && { part }) };
        },
      );
    },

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
          ? { Target: relative(from, mustHave(to.part)) }
          : { Target: to.address, TargetMode: 'External' };
      const file = linksName(from);
      const before =
        index(file) ||
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="${RELATIONSHIPS}"/>`;
      setIndex(file, append(before, 'Relationship', { Id: id, Type: type, ...target }));
      return id;
    },

    /**
     * @param {string} name
     * @param {string} id
     */
    unlink(name, id) {
      const from = name && mustHave(name);
      const file = linksName(from);
      const tag = linkTags(from).find(({ attributes }) => attributes.Id === id);
      if (!tag) throw new Error(`No link ${JSON.stringify(id)} from ${JSON.stringify(name)}`);
      setIndex(file, cut(index(file), tag));
    },

    /** @returns {Promise<Uint8Array>} */
    async save() {
      if (!touched) return file.slice();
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
