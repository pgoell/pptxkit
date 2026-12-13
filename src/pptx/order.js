const DIGITS = [...'0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz'];

/**
 * Keys for a list, in order, with room between them.
 *
 * @param {number} count
 */
export const keysFor = (count) =>
  Array.from({ length: count }, (_, i) => `${i + 1}`.padStart(`${count}`.length, '0'));

/**
 * A key between two others, or after the first if there is no second.
 *
 * @param {string} before
 * @param {string} [after]
 * @returns {string} `before` itself if nothing fits between them
 */
export function keyBetween(before, after) {
  if (after === undefined || !after.startsWith(before)) return `${before}V`;
  let key = before;
  for (const next of after.slice(before.length)) {
    const lower = DIGITS.filter((digit) => digit > '0' && digit < next);
    if (lower.length > 0) return key + lower[Math.floor(lower.length / 2)];
    if (next > '0') return `${key}0V`;
    if (next < '0') break;
    key += next;
  }
  return before;
}

/** @param {string} a @param {string} b */
const compare = (a, b) => (a < b ? -1 : Number(a > b));

/**
 * Nodes as they follow each other.
 *
 * @template {{ order: string }} T
 * @param {Record<string, T>} nodes
 * @returns {[id: string, node: T][]}
 */
export const inOrder = (nodes) =>
  Object.entries(nodes).sort(([a, x], [b, y]) => compare(x.order, y.order) || compare(a, b));

/**
 * The places in a list whose numbers rise, as many as there can be. The others
 * are those that were moved.
 *
 * @param {number[]} numbers
 * @returns {Set<number>}
 */
export function unmoved(numbers) {
  /** @type {number[]} for each length, the place where the best row of that length ends */
  const ends = [];
  /** @type {(number | undefined)[]} */
  const previous = [];
  numbers.forEach((number, place) => {
    let length = ends.findIndex((end) => (numbers[end] ?? 0) >= number);
    if (length < 0) length = ends.length;
    previous[place] = ends[length - 1];
    ends[length] = place;
  });
  const kept = new Set();
  for (let place = ends.at(-1); place !== undefined; place = previous[place]) kept.add(place);
  return kept;
}

/**
 * Keys for a list in which some items were in a list before. Those that were not
 * moved keep their key, so that a list with one new item has one new key.
 *
 * @param {({ key: string, rank: number } | undefined)[]} items `rank` is the place in the list before
 * @returns {string[]}
 */
export function rekey(items) {
  const known = items.flatMap((item, place) => (item ? [{ ...item, place }] : []));
  const kept = [...unmoved(known.map(({ rank }) => rank))].map((i) => known[i]);
  /** @type {string[]} */
  const out = [];
  for (const place of items.keys()) {
    const stays = kept.find((item) => item?.place === place);
    const after = kept.findLast((item) => item && item.place > place);
    out.push(stays?.key ?? keyBetween(out.at(-1) ?? '', after?.key));
  }
  const isOff = (/** @type {number} */ i) =>
    items[i] === undefined || !kept.some((item) => item?.place === i);
  const isTight = out.some(
    (key, i) => isOff(i) && (key <= (out[i - 1] ?? '') || key >= (out[i + 1] ?? `${key}V`)),
  );
  return isTight ? keysFor(items.length) : out;
}
