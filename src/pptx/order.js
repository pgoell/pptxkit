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
  const start = after.slice(0, -1);
  return key === after && start > before ? start : before;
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
 * @param {number[]} [weights] how much each one counts; all the same if left out
 * @returns {Set<number>}
 */
export function unmoved(numbers, weights = numbers.map(() => 1)) {
  /** @type {{ sum: number, previous: number }[]} the best row that ends at each place */
  const rows = [];
  let best = -1;
  for (const [place, number] of numbers.entries()) {
    let [sum, previous] = [0, -1];
    for (const [i, row] of rows.entries())
      if (Number(numbers[i]) < number && row.sum > sum) [sum, previous] = [row.sum, i];
    rows.push({ sum: sum + (weights[place] ?? 1), previous });
    if (Number(rows[place]?.sum) > (rows[best]?.sum ?? 0)) best = place;
  }
  /** @type {Set<number>} */
  const kept = new Set();
  for (let place = best; place >= 0; place = rows[place]?.previous ?? -1) kept.add(place);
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
  const stays = unmoved(known.map(({ rank }) => rank));
  const kept = known.filter((_, i) => stays.has(i));
  /** @type {string[]} */
  const out = [];
  for (const place of items.keys()) {
    const own = kept.find((item) => item.place === place);
    const after = kept.find((item) => item.place > place);
    out.push(own?.key ?? keyBetween(out.at(-1) ?? '', after?.key));
  }
  const isOff = (/** @type {number} */ i) =>
    items[i] === undefined || !kept.some((item) => item.place === i);
  const isTight = out.some(
    (key, i) => isOff(i) && (key <= (out[i - 1] ?? '') || key >= (out[i + 1] ?? `${key}V`)),
  );
  return isTight ? keysFor(items.length) : out;
}
