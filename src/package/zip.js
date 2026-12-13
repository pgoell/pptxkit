/**
 * @typedef {object} Entry
 * @property {Uint8Array} rawName
 * @property {number} flags only the one that says the name is UTF-8
 * @property {number} method 0 is stored, 8 is deflate
 * @property {number} time DOS time in the low 16 bits, DOS date in the high ones
 * @property {number} crc
 * @property {number} size
 * @property {number} attributes
 * @property {Uint8Array} packed
 */

const LOCAL = 0x04034b50;
const CENTRAL = 0x02014b50;
const END = 0x06054b50;
const ENCRYPTED = 1;
const UTF8 = 0x800;
const EPOCH = 0x00210000;

const CRC_TABLE = Uint32Array.from({ length: 256 }, (_, byte) => {
  let crc = byte;
  for (let bit = 0; bit < 8; bit++) crc = crc & 1 ? (crc >>> 1) ^ 0xedb88320 : crc >>> 1;
  return crc;
});

/** @param {Uint8Array} bytes */
function crc32(bytes) {
  let crc = 0xffffffff;
  for (const byte of bytes)
    crc = (crc >>> 8) ^ /** @type {number} */ (CRC_TABLE[(crc ^ byte) & 255]);
  return (crc ^ 0xffffffff) >>> 0;
}

/** @param {Uint8Array} bytes */
const viewOf = (bytes) => new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

/** @param {DataView} view */
function findEnd(view) {
  const last = view.byteLength - 22;
  for (let at = last; at >= Math.max(0, last - 0xffff); at--) {
    if (
      view.getUint32(at, true) === END &&
      at + 22 + view.getUint16(at + 20, true) === view.byteLength
    ) {
      return at;
    }
  }
  throw new Error(
    'Not a .pptx: no zip directory. An old .ppt and a file with a password look like this.',
  );
}

/** @param {Uint8Array} bytes */
function decodeName(bytes) {
  try {
    return new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(bytes);
  } catch {
    return new TextDecoder('windows-1252').decode(bytes);
  }
}

/**
 * Part names are equal without regard to case, and a link may write one with
 * percent signs where the zip has the character itself.
 *
 * @param {string} name
 */
export function nameKey(name) {
  try {
    return decodeURIComponent(name).toLowerCase();
  } catch {
    return name.toLowerCase();
  }
}

/** @param {string} name */
function checkName(name) {
  const parts = name.replace(/\/$/, '').split('/');
  if (/[\\\0]|^[A-Za-z]:/.test(name) || parts.some((part) => ['', '.', '..'].includes(part))) {
    throw new Error(`Unsafe zip entry name: ${JSON.stringify(name)}`);
  }
}

/**
 * @param {Uint8Array} file
 * @param {DataView} view
 * @param {number} at where the directory describes the entry
 * @param {number} end where the directory ends
 */
function readEntry(file, view, at, end) {
  if (at + 46 > end || view.getUint32(at, true) !== CENTRAL)
    throw new Error('Broken zip directory');
  const nameEnd = at + 46 + view.getUint16(at + 28, true);
  const rawName = file.slice(at + 46, nameEnd);
  const name = decodeName(rawName);
  checkName(name);

  const flags = view.getUint16(at + 8, true);
  const method = view.getUint16(at + 10, true);
  if (flags & ENCRYPTED || (method !== 0 && method !== 8)) {
    throw new Error(`Cannot read ${JSON.stringify(name)}: encrypted, or packed in an unknown way`);
  }
  const local = view.getUint32(at + 42, true);
  const found = local + 30 <= end && view.getUint32(local, true) === LOCAL;
  const start = found
    ? local + 30 + view.getUint16(local + 26, true) + view.getUint16(local + 28, true)
    : end;
  const stop = start + view.getUint32(at + 20, true);
  const localName = file.subarray(
    local + 30,
    local + 30 + (found ? view.getUint16(local + 26, true) : 0),
  );
  if (!found || stop > end || String(localName) !== String(rawName))
    throw new Error(`Broken zip entry ${JSON.stringify(name)}`);

  /** @type {Entry} */
  const entry = {
    rawName,
    flags: flags & UTF8,
    method,
    time: view.getUint32(at + 12, true),
    crc: view.getUint32(at + 16, true),
    size: view.getUint32(at + 24, true),
    attributes: view.getUint32(at + 38, true),
    packed: file.subarray(start, stop),
  };
  return {
    name,
    entry,
    next: nameEnd + view.getUint16(at + 30, true) + view.getUint16(at + 32, true),
  };
}

/**
 * Entries in the order of the file's directory. Nothing is unpacked yet.
 *
 * @param {Uint8Array} file
 * @param {number} maxUnpacked
 * @returns {Map<string, Entry>}
 */
export function readZip(file, maxUnpacked) {
  const view = viewOf(file);
  const end = findEnd(view);
  const count = view.getUint16(end + 10, true);
  let at = view.getUint32(end + 16, true);
  if (count === 0xffff || at === 0xffffffff) throw new Error('A zip64 file is not supported');

  /** @type {Map<string, Entry>} */
  const entries = new Map();
  const seen = new Set();
  let unpacked = 0;
  for (let i = 0; i < count; i++) {
    const { name, entry, next } = readEntry(file, view, at, end);
    if (seen.has(nameKey(name)))
      throw new Error(`Two zip entries are named ${JSON.stringify(name)}`);
    seen.add(nameKey(name));
    unpacked += entry.size;
    if (unpacked > maxUnpacked)
      throw new Error(`The file unpacks to more than ${maxUnpacked} bytes`);
    entries.set(name, entry);
    at = next;
  }
  let free = 0;
  for (const { packed } of [...entries.values()].sort(
    (a, b) => a.packed.byteOffset - b.packed.byteOffset,
  )) {
    if (packed.byteOffset < free) throw new Error('Broken zip: its entries share their data');
    free = packed.byteOffset + packed.length;
  }
  return entries;
}

/**
 * @param {string} name
 * @param {Entry} entry
 * @returns {Promise<Uint8Array>}
 */
export async function unpack(name, { method, packed, size, crc }) {
  const broken = (/** @type {unknown} */ cause) =>
    new Error(`Zip entry ${JSON.stringify(name)} is not what the directory says`, { cause });
  let bytes = packed.slice();
  if (method === 8) {
    bytes = new Uint8Array(size);
    let filled = 0;
    const reader = through(packed, new DecompressionStream('deflate-raw')).getReader();
    try {
      for (let next = await reader.read(); !next.done; next = await reader.read()) {
        bytes.set(next.value, filled);
        filled += next.value.length;
      }
    } catch (cause) {
      await reader.cancel().catch(() => {});
      throw broken(cause);
    }
    if (filled !== size) throw broken(`${filled} bytes`);
  }
  if (bytes.length !== size || crc32(bytes) !== crc) throw broken('checksum');
  return bytes;
}

/**
 * @param {Uint8Array} bytes
 * @param {CompressionStream | DecompressionStream} transform
 * @returns {ReadableStream<Uint8Array>}
 */
function through(bytes, transform) {
  const source = new Blob([/** @type {Uint8Array<ArrayBuffer>} */ (bytes)]).stream();
  return source.pipeThrough(/** @type {any} */ (transform));
}

/**
 * @param {string} name
 * @param {Uint8Array} bytes
 * @param {Entry} [before] the entry this one replaces
 * @returns {Promise<Entry>}
 */
export async function pack(name, bytes, before) {
  const stream = through(bytes, new CompressionStream('deflate-raw'));
  return {
    rawName: before?.rawName ?? new TextEncoder().encode(name),
    flags: before?.flags ?? UTF8,
    method: 8,
    time: before?.time ?? EPOCH,
    crc: crc32(bytes),
    size: bytes.length,
    attributes: before?.attributes ?? 0,
    packed: new Uint8Array(await new Response(/** @type {any} */ (stream)).arrayBuffer()),
  };
}

/** @param {Iterable<Entry>} entries */
export function writeZip(entries) {
  const list = [...entries];
  const total = list.reduce((sum, e) => sum + 76 + 2 * e.rawName.length + e.packed.length, 22);
  if (list.length >= 0xffff || total >= 0xffffffff)
    throw new Error('Too big for a zip without zip64');
  const out = new Uint8Array(total);
  const view = viewOf(out);
  let at = 0;

  const header = (/** @type {Entry} */ entry) => {
    view.setUint16(at, 20, true);
    view.setUint16(at + 2, entry.flags, true);
    view.setUint16(at + 4, entry.method, true);
    view.setUint32(at + 6, entry.time, true);
    view.setUint32(at + 10, entry.crc, true);
    view.setUint32(at + 14, entry.packed.length, true);
    view.setUint32(at + 18, entry.size, true);
    view.setUint16(at + 22, entry.rawName.length, true);
  };

  const offsets = list.map((entry) => {
    const offset = at;
    view.setUint32(at, LOCAL, true);
    at += 4;
    header(entry);
    out.set(entry.rawName, at + 26);
    at += 26 + entry.rawName.length;
    out.set(entry.packed, at);
    at += entry.packed.length;
    return offset;
  });
  const directory = at;
  for (const [i, entry] of list.entries()) {
    view.setUint32(at, CENTRAL, true);
    view.setUint16(at + 4, 20, true);
    at += 6;
    header(entry);
    view.setUint32(at + 32, entry.attributes, true);
    view.setUint32(at + 36, /** @type {number} */ (offsets[i]), true);
    out.set(entry.rawName, at + 40);
    at += 40 + entry.rawName.length;
  }
  view.setUint32(at, END, true);
  view.setUint16(at + 8, list.length, true);
  view.setUint16(at + 10, list.length, true);
  view.setUint32(at + 12, at - directory, true);
  view.setUint32(at + 16, directory, true);
  return out;
}
