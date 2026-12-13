import { isObject } from '../../deck/index.js';
import { child, written } from '../../xml/index.js';
import { colorXml, kindOf } from '../ooxml.js';
import { readXml, slotsIn } from '../read.js';
import { changed, setBox } from '../shape/index.js';

/**
 * @typedef {import('../../xml/index.js').Xml} Xml
 * @typedef {import('../../xml/index.js').Element} Element
 * @typedef {import('../../deck/model.js').Fields} Fields
 * @typedef {import('./job.js').Job} Job
 */

/**
 * @param {Job} job
 * @param {string} part
 * @param {(xml: Xml) => void} change
 */
async function edit({ pptx }, part, change) {
  const xml = await readXml(pptx, part);
  const { text } = xml;
  change(xml);
  if (xml.text !== text) pptx.write(part, xml.text);
}

/**
 * @param {Xml} xml
 * @param {string} name such as `accent1`
 * @param {unknown} value
 */
function setColor(xml, name, value) {
  const old = child(xml.root, 'themeElements', 'clrScheme', name)?.children[0];
  const color = typeof value === 'string' && value.startsWith('#') && colorXml(value);
  if (!old || !color) return false;
  xml.replace(old, color);
  return true;
}

/**
 * @param {Xml} xml
 * @param {string} name `major` or `minor`
 * @param {unknown} value
 */
function setFont(xml, name, value) {
  const old = child(xml.root, 'themeElements', 'fontScheme', `${name}Font`, 'latin');
  if (!old || typeof value !== 'string') return false;
  xml.set(old, { typeface: value, panose: undefined });
  return true;
}

/**
 * @param {Job} job
 * @param {string | undefined} part
 * @param {Fields} before
 * @param {Fields} after
 */
async function writeTheme(job, part, before, after) {
  const names = changed(before, after);
  if (names.length === 0) return;
  if (!part) return job.lose({ what: 'theme' });
  await edit(job, part, (xml) => {
    for (const [group, set] of /** @type {const} */ ([
      ['colors', setColor],
      ['fonts', setFont],
    ])) {
      const now = isObject(after[group]) ? after[group] : {};
      for (const name of changed(before[group], now))
        if (!set(xml, name, now[name])) job.lose({ what: `theme/${group}/${name}` });
    }
  });
  for (const name of names)
    if (name !== 'colors' && name !== 'fonts') job.lose({ what: `theme/${name}` });
}

/**
 * @param {Xml} xml
 * @param {string} key
 * @param {Fields | undefined} before
 * @param {Fields | undefined} after
 * @param {boolean} canBeEmpty whether it can leave its place to the master
 */
function writeSlot(xml, key, before, after, canBeEmpty) {
  if (!before || !isObject(after) || changed(before, after).some((name) => name !== 'box'))
    return false;
  if (!after.box && !canBeEmpty) return false;
  return setBox(xml, () => /** @type {Element} */ (slotsIn(xml).get(key)), after.box);
}

/**
 * @param {Job} job
 * @param {'masters' | 'layouts'} kind
 * @param {string} id
 * @param {Fields} before
 * @param {Fields} after
 */
async function writeNode(job, kind, id, before, after) {
  const { part = '', theme } = job.origin.parts.get(id) ?? {};
  const lose = (/** @type {string} */ what) => job.lose({ what: `${kind}/${id}/${what}` });
  if (before.theme) await writeTheme(job, theme, before.theme, after.theme ?? {});
  const others = changed(before, after).filter(
    (name) => name !== 'slots' && !(name === 'theme' && before.theme),
  );
  await edit(job, part, (xml) => {
    const slide = child(xml.root, 'cSld');
    for (const name of others) {
      const canWrite = kind === 'layouts' && name === 'name' && typeof after.name === 'string';
      if (slide && canWrite) xml.set(slide, { name: after.name });
      else lose(name);
    }
    const slots = isObject(after.slots) ? after.slots : {};
    for (const key of changed(before.slots, slots)) {
      if (!writeSlot(xml, key, before.slots[key], slots[key], kind === 'layouts'))
        lose(`slots/${key}`);
    }
  });
}

/**
 * Writes what a deck has besides its slides.
 *
 * @param {Job} job
 */
export async function writeFrame(job) {
  const { origin, deck, pptx } = job;
  const before = origin.deck;
  const [first] = Object.keys(before.masters);
  await writeTheme(job, origin.parts.get(first ?? '')?.theme, before.theme, deck.theme);
  for (const kind of /** @type {const} */ (['masters', 'layouts'])) {
    for (const id of changed(before[kind], deck[kind])) {
      const [old, now] = [before[kind][id], deck[kind][id]];
      if (old && now) await writeNode(job, kind, id, old, now);
      else job.lose({ what: `${kind}/${id}` });
    }
  }
  for (const name of changed(before, deck)) {
    const isElsewhere = ['schema', 'id', 'version', 'origin', 'theme', 'masters', 'layouts'];
    if ([...isElsewhere, 'slides', 'title'].includes(name)) continue;
    job.lose({ what: name });
  }
  if (deck.title === before.title) return;
  const core = pptx.links('').find((link) => kindOf(link) === 'core-properties')?.part;
  if (!core) return job.lose({ what: 'title' });
  await edit(job, core, (xml) => writeTitle(xml, deck.title));
}

/**
 * @param {Xml} xml
 * @param {string} title
 */
function writeTitle(xml, title) {
  const space = 'http://purl.org/dc/elements/1.1/';
  xml.put(xml.root, ['title'], `<dc:title xmlns:dc="${space}">${written(title)}</dc:title>`, [
    'title',
  ]);
}
