import { NAMESPACES } from '../xml/index.js';

/** @typedef {import('../xml/index.js').Element} Element */

export const RELATION = `${NAMESPACES.r}/`;
export const CONTENT = 'application/vnd.openxmlformats-officedocument.';

/** The children of `presentation`, as far as anything here is put among them. */
export const IN_MAIN = ['sldMasterIdLst', 'notesMasterIdLst', 'handoutMasterIdLst', 'sldIdLst'];

const EMU = 6350;

/** Four digits give back the exact number, and hide what a division by 6350 leaves. */
const round = (/** @type {number} */ value) => Math.round(value * 1e4) / 1e4;

/** @param {string | undefined} emu */
export const toPx = (emu) => round(Number(emu) / EMU);

/** @param {number} px */
export const toEmu = (px) => String(Math.round(px * EMU));

/** The longest length and the widest angle that the format has room for. */
const MOST = { emu: 27_273_042_316_900, angle: 2 ** 31 - 1 };

/**
 * Whether a box can be written. A deck checks those of blocks only, and not their size.
 *
 * @param {unknown} box
 */
export function isWritable(box) {
  if (typeof box !== 'object' || box === null) return false;
  const { x, y, w, h, rot = 0 } = /** @type {Record<string, unknown>} */ (box);
  const isIn = (
    /** @type {unknown} */ value,
    /** @type {number} */ unit,
    /** @type {number} */ most,
  ) => typeof value === 'number' && Math.abs(value * unit) <= most;
  return (
    [x, y, w, h].every((value) => isIn(value, EMU, MOST.emu)) &&
    Number(w) >= 0 &&
    Number(h) >= 0 &&
    isIn(rot, 60_000, MOST.angle)
  );
}

/** @param {string | undefined} angle */
export const toDegrees = (angle) => round(Number(angle ?? 0) / 60_000);

/** @param {string | undefined} size in hundredths of a point; a point is 2 px */
export const toTextPx = (size) => round(Number(size) / 50);

/** @param {string | undefined} value */
export const toFlag = (value) => value === '1' || value === 'true';

/** @param {string | undefined} value */
export const isOff = (value) => value === '0' || value === 'false';

/**
 * A property of an object itself: an id or a field may be called `toString`.
 *
 * @template T
 * @param {Record<string, T>} object
 * @param {string} name
 * @returns {T | undefined}
 */
export const own = (object, name) => (Object.hasOwn(object, name) ? object[name] : undefined);

/** @param {{ type: string }} link @returns {string} such as `slide` */
export const kindOf = (link) => link.type.split('/').at(-1) ?? '';

/**
 * The ids of the links that an element uses itself, with the attribute's name.
 *
 * @param {Element} element
 */
export const linkIdsOf = ({ attributes, scope }) =>
  Object.entries(attributes)
    .filter(([name, value]) => {
      const [prefix = '', local] = name.split(':');
      return local && value && scope[prefix]?.endsWith('/officeDocument/2006/relationships');
    })
    .map(([name, id]) => ({ name, id }));

/**
 * @param {Element | undefined} element
 * @param {string} local
 * @returns {string | undefined} the id in an attribute such as `r:embed`
 */
export const linkId = (element, local) =>
  element && linkIdsOf(element).find(({ name }) => name.endsWith(`:${local}`))?.id;

const SCHEME =
  /^(bg1|tx1|bg2|tx2|accent[1-6]|hlink|folHlink|dk1|lt1|dk2|lt2|phClr|bg1|black|white)$/;

const MAX = 2 ** 31 - 1;
/**
 * How a colour can be changed, with the least and the most that the schema allows.
 *
 * @type {Record<string, [least: number, most: number] | []>}
 */
const CHANGES = {
  ...{ alpha: [0, 100_000], tint: [0, 100_000], shade: [0, 100_000], hue: [0, 21_599_999] },
  ...{ alphaMod: [0, MAX], alphaOff: [-100_000, 100_000], hueMod: [0, MAX], hueOff: [-MAX, MAX] },
  ...{ sat: [-MAX, MAX], satMod: [-MAX, MAX], satOff: [-MAX, MAX] },
  ...{ lum: [-MAX, MAX], lumMod: [-MAX, MAX], lumOff: [-MAX, MAX] },
  ...{ comp: [], inv: [], gray: [], gamma: [], invGamma: [] },
};

/** @param {string} change such as `lumMod:75000` */
function isChange(change) {
  const [name = '', value] = change.split(':');
  const [least, most] = own(CHANGES, name) ?? [];
  if (least === undefined || most === undefined)
    return Object.hasOwn(CHANGES, name) && value === undefined;
  return /^-?\d{1,10}$/.test(value ?? '') && Number(value) >= least && Number(value) <= most;
}

/**
 * A colour as text: `#1f3864` or `accent1`, then how it is changed, as in
 * `accent1+lumMod:75000`. The numbers are PowerPoint's: 100000 is all of it.
 *
 * @param {Element | undefined} holder what the colour lies in, such as a solidFill
 * @returns {string | undefined} undefined for a kind of colour that has no such text
 */
export function readColor(holder) {
  const color = holder?.children[0];
  if (!color) return undefined;
  const { val, lastClr } = color.attributes;
  const hex = color.local === 'srgbClr' ? val : color.local === 'sysClr' ? lastClr : undefined;
  const name = color.local === 'schemeClr' || color.local === 'prstClr' ? val : undefined;
  const base = hex ? `#${hex.toLowerCase()}` : name;
  if (!base) return undefined;
  const changes = color.children.map(
    ({ local, attributes }) => `+${local}${attributes.val ? `:${attributes.val}` : ''}`,
  );
  return base + changes.join('');
}

/**
 * @param {unknown} color
 * @returns {string | undefined} undefined if it is no colour that can be written
 */
export function colorXml(color) {
  if (typeof color !== 'string') return undefined;
  const [base = '', ...changes] = color.split('+');
  const hex = /^#([\da-f]{6})$/i.exec(base)?.[1];
  if ((!hex && !SCHEME.test(base)) || !changes.every(isChange)) return undefined;
  const kind = hex ? 'srgbClr' : /^(black|white)$/.test(base) ? 'prstClr' : 'schemeClr';
  const inside = changes.map((change) => {
    const [name, value] = change.split(':');
    return `<a:${name}${value ? ` val="${value}"` : ''}/>`;
  });
  return `<a:${kind} val="${hex?.toUpperCase() ?? base}">${inside.join('')}</a:${kind}>`;
}
