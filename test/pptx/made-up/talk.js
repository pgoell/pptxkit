import { strToU8, zipSync } from 'fflate';

const declaration = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const drawing = 'http://schemas.openxmlformats.org/drawingml/2006';
const types = 'application/vnd.openxmlformats-officedocument';
const spaces = `xmlns:a="${drawing}/main" xmlns:r="${office}" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"`;

/** @param {[id: string, type: string, target: string, mode?: string][]} list */
const links = (...list) =>
  `${declaration}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list
    .map(
      ([id, type, target, mode]) =>
        `<Relationship Id="${id}" Type="${type.includes('/') ? type : `${office}/${type}`}" Target="${target}"${mode ? ` TargetMode="${mode}"` : ''}/>`,
    )
    .join('')}</Relationships>`;

const group =
  '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';
const id = (/** @type {string} */ hex) =>
  `<a:extLst><a:ext uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}"><a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" id="{${hex}0000000-0000-4000-8000-000000000000}"/></a:ext></a:extLst>`;
const place = (/** @type {number[]} */ ...[x = 0, y = 0, w = 0, h = 0]) =>
  `<a:off x="${x * 6350}" y="${y * 6350}"/><a:ext cx="${w * 6350}" cy="${h * 6350}"/>`;

/**
 * @param {string} type
 * @param {string} inside
 * @param {string} [box]
 */
const slot = (type, inside, box = '') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph ${type}/></p:nvPr></p:nvSpPr><p:spPr>${box}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${inside}</p:txBody></p:sp>`;

const title = slot(
  'type="title"',
  '<a:p><a:r><a:rPr lang="en-GB" dirty="0"/><a:t>Dra</a:t></a:r><a:r><a:rPr lang="de-DE" err="1"/><a:t>ft</a:t></a:r><a:endParaRPr lang="en-GB"/></a:p>',
);
const bullets = `<p:sp><p:nvSpPr><p:cNvPr id="3" name="Points" descr="Two points">${id('3')}</p:cNvPr><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm rot="5400000" flipH="1">${place(100, 300, 800, 400)}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="accent1"><a:lumMod val="75000"/></a:schemeClr></a:solidFill><a:effectLst><a:glow rad="63500"><a:srgbClr val="FF0000"/></a:glow></a:effectLst></p:spPr><p:txBody><a:bodyPr><a:normAutofit fontScale="90000"/></a:bodyPr><a:lstStyle/><a:p><a:pPr marL="342900" indent="-342900"><a:buFont typeface="Arial"/><a:buChar char="•"/></a:pPr><a:r><a:rPr lang="en-GB" sz="2400" b="1" spc="30"><a:solidFill><a:srgbClr val="1F3864"/></a:solidFill><a:latin typeface="Georgia"/></a:rPr><a:t>One </a:t></a:r><a:r><a:rPr lang="en-GB" sz="2400"><a:hlinkClick r:id="rId5"/></a:rPr><a:t>link</a:t></a:r><a:br><a:rPr lang="en-GB" sz="2400"/></a:br><a:r><a:rPr lang="en-GB" sz="2400"/><a:t>&amp; more</a:t></a:r></a:p><a:p><a:pPr lvl="1" algn="ctr"/><a:r><a:rPr/><a:t>Two</a:t></a:r></a:p></p:txBody></p:sp>`;
const picture = `<p:pic><p:nvPicPr><p:cNvPr id="4" name="Logo">${id('4')}</p:cNvPr><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId3"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm>${place(1500, 50, 300, 100)}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
const smartArt = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="5" name="Process"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm>${place(200, 720, 600, 300)}</p:xfrm><a:graphic><a:graphicData uri="${drawing}/diagram"><dgm:relIds xmlns:dgm="${drawing}/diagram" r:dm="rId6" r:lo="rId7" r:qs="rId8" r:cs="rId9"/></a:graphicData></a:graphic></p:graphicFrame>`;
const formula = `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14"><p:sp><p:nvSpPr><p:cNvPr id="6" name="Formula"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm>${place(900, 720, 200, 60)}</a:xfrm></p:spPr></p:sp></mc:Choice><mc:Fallback><p:sp><p:nvSpPr><p:cNvPr id="6" name="Formula"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm>${place(900, 720, 200, 60)}</a:xfrm></p:spPr></p:sp></mc:Fallback></mc:AlternateContent>`;
const arrow = `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="7" name="Arrow"/><p:cNvCxnSpPr><a:stCxn id="3" idx="0"/><a:endCxn id="4" idx="1"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm>${place(900, 100, 600, 200)}</a:xfrm><a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>`;

let timer = 10;
/** An effect by click, as PowerPoint nests it. @param {string} target */
const effect = (target) =>
  `<p:par><p:cTn id="${++timer}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="${++timer}" fill="hold"><p:childTnLst><p:par><p:cTn id="${++timer}" presetID="1" presetClass="entr" fill="hold" nodeType="clickEffect"><p:childTnLst><p:set><p:cBhvr><p:cTn id="${++timer}" dur="1"/><p:tgtEl>${target}</p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>`;
const timing = `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${effect('<p:spTgt spid="3"><p:txEl><p:pRg st="0" end="0"/></p:txEl></p:spTgt>')}${effect('<p:spTgt spid="3"><p:txEl><p:pRg st="1" end="1"/></p:txEl></p:spTgt>')}${effect('<p:spTgt spid="4"/>')}</p:childTnLst></p:cTn></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst><p:bldP spid="3" grpId="0" build="p"/></p:bldLst></p:timing>`;

const chart = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="3" name="Numbers"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm>${place(100, 300, 900, 500)}</p:xfrm><a:graphic><a:graphicData uri="${drawing}/chart"><c:chart xmlns:c="${drawing}/chart" r:id="rId3"/></a:graphicData></a:graphic></p:graphicFrame>`;
const twice = `<p:sp><p:nvSpPr><p:cNvPr id="3" name="Same id"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm>${place(1200, 300, 100, 100)}</a:xfrm><a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst/></a:custGeom><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs><a:gs pos="100000"><a:srgbClr val="000000"/></a:gs></a:gsLst><a:lin ang="0" scaled="0"/></a:gradFill></p:spPr></p:sp>`;

/**
 * @param {string} shapes
 * @param {string} [after]
 * @param {string} [attributes]
 */
const slide = (shapes, after = '', attributes = '') =>
  `${declaration}<p:sld ${spaces}${attributes}><p:cSld><p:spTree>${group}${shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>${after}</p:sld>`;

const map =
  '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>';
const colors = ['dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6']
  .concat('hlink', 'folHlink')
  .map((name, i) => `<a:${name}><a:srgbClr val="${`${i}`.repeat(6)}"/></a:${name}>`)
  .join('');
const fonts = (/** @type {string} */ name) =>
  `<a:latin typeface="${name}" panose="02000000000000000000"/><a:ea typeface=""/><a:cs typeface=""/>`;
const line = '<a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>';
const solid = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
const plain = '<a:effectStyle><a:effectLst/></a:effectStyle>';
const theme = `${declaration}<a:theme xmlns:a="${drawing}/main" name="Made up"><a:themeElements><a:clrScheme name="Made up"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>${colors}</a:clrScheme><a:fontScheme name="Made up"><a:majorFont>${fonts('Georgia')}</a:majorFont><a:minorFont>${fonts('Arial')}</a:minorFont></a:fontScheme><a:fmtScheme name="Made up"><a:fillStyleLst>${solid.repeat(3)}</a:fillStyleLst><a:lnStyleLst>${line.repeat(3)}</a:lnStyleLst><a:effectStyleLst>${plain.repeat(3)}</a:effectStyleLst><a:bgFillStyleLst>${solid.repeat(3)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`;

const layout = (/** @type {string} */ name, /** @type {string} */ shapes) =>
  `${declaration}<p:sldLayout ${spaces}><p:cSld name="${name}"><p:spTree>${group}${shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`;
const empty = '<a:p><a:endParaRPr lang="en-GB"/></a:p>';

const data = `${declaration}<dgm:dataModel xmlns:dgm="${drawing}/diagram" xmlns:a="${drawing}/main"><dgm:ptLst/><dgm:cxnLst/><dgm:bg/><dgm:whole/><dgm:extLst><a:ext uri="http://schemas.microsoft.com/office/drawing/2008/diagram"><dsp:dataModelExt xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" relId="rId10" minVer="http://schemas.openxmlformats.org/drawingml/2006/diagram"/></a:ext></dgm:extLst></dgm:dataModel>`;

const override = (/** @type {string} */ part, /** @type {string} */ type) =>
  `<Override PartName="/${part}" ContentType="${type}"/>`;
const typeList = [
  ['ppt/presentation.xml', 'presentationml.presentation.main'],
  ['ppt/slideMasters/slideMaster1.xml', 'presentationml.slideMaster'],
  ['ppt/slideLayouts/slideLayout1.xml', 'presentationml.slideLayout'],
  ['ppt/slideLayouts/slideLayout2.xml', 'presentationml.slideLayout'],
  ['ppt/theme/theme1.xml', 'theme'],
  ['ppt/slides/slide1.xml', 'presentationml.slide'],
  ['ppt/slides/slide2.xml', 'presentationml.slide'],
  ['ppt/slides/slide3.xml', 'presentationml.slide'],
  ['ppt/charts/chart1.xml', 'drawingml.chart'],
  ['ppt/diagrams/data1.xml', 'drawingml.diagramData'],
  ['ppt/diagrams/layout1.xml', 'drawingml.diagramLayout'],
  ['ppt/diagrams/quickStyle1.xml', 'drawingml.diagramStyle'],
  ['ppt/diagrams/colors1.xml', 'drawingml.diagramColors'],
];

/** The text of each part. Made up: no real deck, and no real person's words. */
export const texts = {
  '[Content_Types].xml': `${declaration}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="xlsx" ContentType="${types}.spreadsheetml.sheet"/>${typeList.map(([part = '', type]) => override(part, `${types}.${type}+xml`)).join('')}${override('ppt/diagrams/drawing1.xml', 'application/vnd.ms-office.drawingml.diagramDrawing+xml')}${override('docProps/core.xml', 'application/vnd.openxmlformats-package.core-properties+xml')}</Types>`,
  '_rels/.rels': links(
    ['rId1', 'officeDocument', 'ppt/presentation.xml'],
    [
      'rId2',
      'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
      'docProps/core.xml',
    ],
  ),
  'docProps/core.xml': `${declaration}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>A talk</dc:title><dc:creator>Nobody</dc:creator></cp:coreProperties>`,
  'ppt/presentation.xml': `${declaration}<p:presentation ${spaces}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rId2"/><p:sldId id="257" r:id="rId3"/><p:sldId id="258" r:id="rId4"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/><p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"><p14:section name="Start" id="{10000000-0000-4000-8000-000000000000}"><p14:sldIdLst><p14:sldId id="256"/></p14:sldIdLst></p14:section><p14:section name="Rest" id="{20000000-0000-4000-8000-000000000000}"><p14:sldIdLst><p14:sldId id="257"/><p14:sldId id="258"/></p14:sldIdLst></p14:section></p14:sectionLst></p:ext></p:extLst></p:presentation>`,
  'ppt/_rels/presentation.xml.rels': links(
    ['rId1', 'slideMaster', 'slideMasters/slideMaster1.xml'],
    ['rId2', 'slide', 'slides/slide1.xml'],
    ['rId3', 'slide', 'slides/slide2.xml'],
    ['rId4', 'slide', 'slides/slide3.xml'],
    ['rId5', 'theme', 'theme/theme1.xml'],
  ),
  'ppt/theme/theme1.xml': theme,
  'ppt/slideMasters/slideMaster1.xml': `${declaration}<p:sldMaster ${spaces}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>${group}${slot('type="title"', empty, `<a:xfrm>${place(100, 50, 1720, 150)}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`)}</p:spTree></p:cSld>${map}<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/><p:sldLayoutId id="2147483650" r:id="rId2"/></p:sldLayoutIdLst></p:sldMaster>`,
  'ppt/slideMasters/_rels/slideMaster1.xml.rels': links(
    ['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'],
    ['rId2', 'slideLayout', '../slideLayouts/slideLayout2.xml'],
    ['rId3', 'theme', '../theme/theme1.xml'],
  ),
  'ppt/slideLayouts/slideLayout1.xml': layout('Title only', slot('type="title"', empty)),
  'ppt/slideLayouts/_rels/slideLayout1.xml.rels': links([
    'rId1',
    'slideMaster',
    '../slideMasters/slideMaster1.xml',
  ]),
  'ppt/slideLayouts/slideLayout2.xml': layout(
    'Title low',
    slot('type="title"', empty, `<a:xfrm>${place(100, 800, 1720, 150)}</a:xfrm>`),
  ),
  'ppt/slideLayouts/_rels/slideLayout2.xml.rels': links([
    'rId1',
    'slideMaster',
    '../slideMasters/slideMaster1.xml',
  ]),
  'ppt/slides/slide1.xml': slide(
    title + bullets + picture + smartArt + formula + arrow,
    `<p:transition><p:fade/></p:transition>${timing}`,
  ),
  'ppt/slides/_rels/slide1.xml.rels': links(
    ['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'],
    ['rId3', 'image', '../media/image1.png'],
    ['rId5', 'hyperlink', 'https://example.com/?a=1&amp;b=2', 'External'],
    ['rId6', 'diagramData', '../diagrams/data1.xml'],
    ['rId7', 'diagramLayout', '../diagrams/layout1.xml'],
    ['rId8', 'diagramQuickStyle', '../diagrams/quickStyle1.xml'],
    ['rId9', 'diagramColors', '../diagrams/colors1.xml'],
    [
      'rId10',
      'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing',
      '../diagrams/drawing1.xml',
    ],
  ),
  'ppt/slides/slide2.xml': slide(chart + twice, '', ' show="0"'),
  'ppt/slides/_rels/slide2.xml.rels': links(
    ['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'],
    ['rId3', 'chart', '../charts/chart1.xml'],
  ),
  'ppt/slides/slide3.xml': slide(
    slot(
      'type="title"',
      '<a:p><a:r><a:rPr lang="en-GB"><a:hlinkClick r:id="rId2" action="ppaction://hlinksldjump"/></a:rPr><a:t>Back to the numbers</a:t></a:r></a:p>',
    ),
  ),
  'ppt/slides/_rels/slide3.xml.rels': links(
    ['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'],
    ['rId2', 'slide', 'slide2.xml'],
  ),
  'ppt/charts/chart1.xml': `${declaration}<c:chartSpace xmlns:c="${drawing}/chart" xmlns:a="${drawing}/main" xmlns:r="${office}"><c:chart><c:plotArea><c:layout/></c:plotArea></c:chart><c:externalData r:id="rId1"/></c:chartSpace>`,
  'ppt/charts/_rels/chart1.xml.rels': links(['rId1', 'package', '../embeddings/book1.xlsx']),
  'ppt/embeddings/book1.xlsx': 'a stand-in for a workbook',
  'ppt/diagrams/data1.xml': data,
  'ppt/diagrams/layout1.xml': `${declaration}<dgm:layoutDef xmlns:dgm="${drawing}/diagram"/>`,
  'ppt/diagrams/quickStyle1.xml': `${declaration}<dgm:styleDef xmlns:dgm="${drawing}/diagram"/>`,
  'ppt/diagrams/colors1.xml': `${declaration}<dgm:colorsDef xmlns:dgm="${drawing}/diagram"/>`,
  'ppt/diagrams/drawing1.xml': `${declaration}<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram"/>`,
};

const pixel = Uint8Array.from(
  atob(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
  ),
  (letter) => letter.charCodeAt(0),
);

/**
 * A made-up talk of three slides, zipped by fflate. Slide 1 has a title, a text
 * box with two animated points, a picture, a stand-in SmartArt, a formula in two
 * versions and a connector. Slide 2 is hidden, has a chart, and has one shape id
 * twice. Slide 3 links to slide 2.
 *
 * @param {Partial<Record<string, string>>} [others] parts with another text
 */
export const talk = (others = {}) =>
  zipSync(
    {
      ...Object.fromEntries(
        Object.entries({ ...texts, ...others }).map(([name, text]) => [name, strToU8(text ?? '')]),
      ),
      'ppt/media/image1.png': pixel,
    },
    { mtime: new Date(2020, 1, 2, 3, 4, 6) },
  );
