import { NAMESPACES, Xml } from '../../xml/index.js';
import { CONTENT, IN_MAIN, kindOf, RELATION } from '../ooxml.js';
import { notesBody, readXml } from '../read.js';
import { areParas, isPlain, writeParas } from '../shape/text.js';

/**
 * @typedef {import('./job.js').Job} Job
 * @typedef {import('../read.js').ReadPart} ReadPart
 */

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const SPACES = Object.entries(NAMESPACES)
  .map(([name, uri]) => ` xmlns:${name}="${uri}"`)
  .join('');
const GROUP =
  '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';
const MAP =
  'bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"';

/**
 * The picture of a slide, and the text below it.
 *
 * @param {string} picture where the picture is, or nothing to take the master's place
 * @param {string} text
 */
const tree = (picture, text) =>
  `<p:spTree>${GROUP}<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr>${picture}</p:spPr></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr>${text}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp></p:spTree>`;

/**
 * @param {number} y
 * @param {number} height
 */
const place = (y, height) =>
  `<a:xfrm><a:off x="685800" y="${y}"/><a:ext cx="5486400" cy="${height}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`;

const NOTES = `${HEAD}<p:notes${SPACES}><p:cSld>${tree('', '')}</p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`;
const FRAME =
  '<a:noFill/><a:ln w="12700"><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln>';
const MASTER = `${HEAD}<p:notesMaster${SPACES}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>${tree(place(1143000, 3086100) + FRAME, place(4400550, 3600450))}</p:cSld><p:clrMap ${MAP}/></p:notesMaster>`;

/**
 * @param {Job} job
 * @returns {Promise<string | undefined>} the part of the notes master, made if the file has none
 */
async function notesMaster(job) {
  const { pptx, origin } = job;
  const known = pptx.links(origin.main).find((link) => kindOf(link) === 'notesMaster')?.part;
  if (known) return known;
  const first = origin.deck.layouts[Object.keys(origin.deck.layouts)[0] ?? '']?.master;
  const theme = origin.parts.get(first)?.theme;
  if (!theme) return undefined;
  const part = pptx.freeName('ppt/notesMasters/notesMaster.xml');
  pptx.add(part, MASTER, `${CONTENT}presentationml.notesMaster+xml`);
  pptx.link(part, `${RELATION}theme`, { part: await pptx.copy(theme, () => true) });
  const id = pptx.link(origin.main, `${RELATION}notesMaster`, { part });
  const xml = await job.main();
  const list = `<p:notesMasterIdLst xmlns:p="${NAMESPACES.p}" xmlns:r="${NAMESPACES.r}"><p:notesMasterId r:id="${id}"/></p:notesMasterIdLst>`;
  xml.put(xml.root, ['notesMasterIdLst'], list, IN_MAIN);
  return part;
}

/**
 * @param {Job} job
 * @param {string} slide the slide's part
 */
async function addNotes(job, slide) {
  const { pptx } = job;
  const master = await notesMaster(job);
  if (!master) return undefined;
  const part = pptx.freeName('ppt/notesSlides/notesSlide.xml');
  pptx.add(part, NOTES, `${CONTENT}presentationml.notesSlide+xml`);
  pptx.link(part, `${RELATION}notesMaster`, { part: master });
  pptx.link(part, `${RELATION}slide`, { part: slide });
  pptx.link(slide, `${RELATION}notesSlide`, { part });
  return part;
}

/**
 * @param {Job} job
 * @param {string} slide
 * @param {ReadPart} from
 * @param {unknown} paras
 */
export async function writeNotes(job, slide, from, paras) {
  if (!areParas(paras)) return job.lose({ what: 'notes', slide });
  const part = from.notes ?? (await addNotes(job, from.part));
  const xml = part && (await readXml(job.pptx, part));
  const before = xml && new Xml(xml.text);
  const links = part ? job.pptx.links(part) : [];
  const body = xml && notesBody(xml);
  if (!part || !before || !body || !isPlain(body)) return job.lose({ what: 'notes', slide });
  writeParas(xml, body, paras, job.linksFrom(part), (what) =>
    job.lose({ what: `${what} in the notes`, slide }),
  );
  await job.dropLinks(part, before, xml, links);
  job.pptx.write(part, xml.text);
}
