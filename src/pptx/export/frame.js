import { isObject } from '../../deck/index.js';
import { child, fitted, isWritten, written } from '../../xml/index.js';
import { colorXml, kindOf, own, RELATION } from '../ooxml.js';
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

/** @param {unknown} name */
const isName = (name) => typeof name === 'string' && isWritten(name);

/**
 * @param {Xml} xml
 * @param {string} name such as `accent1`
 * @param {unknown} value
 */
function setColor(xml, name, value) {
  const old = child(xml.root, 'themeElements', 'clrScheme', name)?.children[0];
  const color = typeof value === 'string' && value.startsWith('#') && colorXml(value);
  if (!old || !color) return false;
  xml.replace(old, fitted(color, old.parent?.scope ?? {}));
  return true;
}

/**
 * @param {Xml} xml
 * @param {string} name `major` or `minor`
 * @param {unknown} value
 */
function setFont(xml, name, value) {
  const old = child(xml.root, 'themeElements', 'fontScheme', `${name}Font`, 'latin');
  if (!old || typeof value !== 'string' || !isWritten(value)) return false;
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
        if (!set(xml, name, own(now, name))) job.lose({ what: `theme/${group}/${name}` });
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
      const canWrite = kind === 'layouts' && name === 'name' && isName(after.name);
      if (slide && canWrite) xml.set(slide, { name: after.name });
      else lose(name);
    }
    const slots = isObject(after.slots) ? after.slots : {};
    for (const key of changed(before.slots, slots)) {
      if (!writeSlot(xml, key, own(before.slots, key), own(slots, key), kind === 'layouts'))
        lose(`slots/${key}`);
    }
  });
}

/**
 * Gives each master a theme of its own before one of them changes: a file can
 * share one, and a deck says what each master's is.
 *
 * @param {Job} job
 */
async function splitThemes({ origin, deck, pptx }) {
  const themeOf = (
    /** @type {import('../../deck/model.js').Deck} */ from,
    /** @type {string} */ id,
  ) => own(from.masters, id)?.theme ?? from.theme;
  const ids = Object.keys(origin.deck.masters);
  if (ids.every((id) => changed(themeOf(origin.deck, id), themeOf(deck, id)).length === 0)) return;
  const used = new Set();
  for (const id of ids) {
    const master = origin.parts.get(id);
    if (!master?.theme) continue;
    if (used.has(master.theme)) {
      const old = master.links.find((link) => link.part === master.theme);
      if (old) pptx.unlink(master.part, old.id);
      master.theme = await pptx.copy(master.theme, () => true);
      pptx.link(master.part, old?.type ?? `${RELATION}theme`, { part: master.theme });
    }
    used.add(master.theme);
  }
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
  await splitThemes(job);
  await writeTheme(job, origin.parts.get(first ?? '')?.theme, before.theme, deck.theme);
  for (const kind of /** @type {const} */ (['masters', 'layouts'])) {
    for (const id of changed(before[kind], deck[kind])) {
      const [old, now] = [own(before[kind], id), own(deck[kind], id)];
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
  if (!isWritten(deck.title)) return job.lose({ what: 'title' });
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
