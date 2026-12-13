import { strToU8, zipSync } from 'fflate';

const declaration = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const main = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const drawing = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const types = 'application/vnd.openxmlformats-officedocument';

/** @param {[string, string, string, string?][]} links */
const links = (...links) =>
  `${declaration}\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${links
    .map(
      ([id, type, target, mode]) =>
        `<Relationship Id='${id}' Type="${office}/${type}" Target="${target}"${mode ?? ''}/>`,
    )
    .join('\r\n')}</Relationships>`;

/**
 * A made-up deck with what a careless rewrite loses: a chart, notes, a build,
 * an extension nobody knows, CRLF, single quotes, a byte order mark, a stored
 * picture and an empty element with a space.
 */
export const parts = {
  '[Content_Types].xml': strToU8(
    `${declaration}\r\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="PNG" ContentType="image/png"/><Override PartName="/ppt/presentation.xml" ContentType="${types}.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="${types}.presentationml.slide+xml"></Override><Override PartName="/ppt/notesSlides/notesSlide1.xml" ContentType="${types}.presentationml.notesSlide+xml"/><Override PartName="/ppt/charts/chart1.xml" ContentType="${types}.drawingml.chart+xml"/></Types>`,
  ),
  '_rels/.rels': strToU8(links(['rId1', 'officeDocument', 'ppt/presentation.xml'])),
  'ppt/presentation.xml': strToU8(
    `${declaration}\r\n<p:presentation xmlns:p="${main}" xmlns:r="${office}"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst></p:presentation>`,
  ),
  'ppt/_rels/presentation.xml.rels': strToU8(links(['rId1', 'slide', '/ppt/slides/slide1.xml'])),
  'ppt/slides/slide1.xml': strToU8(
    `﻿${declaration}\r\n<p:sld xmlns:p='${main}' xmlns:a="${drawing}"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id='2' name="Title 1" /></p:nvSpPr><p:txBody><a:p><a:r><a:t>Café &amp; caf&#233;</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld><p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"/></p:par></p:tnLst></p:timing><p:extLst><p:ext uri="{00000000-1111-2222-3333-444444444444}"><x:odd xmlns:x="urn:made-up"><![CDATA[<kept> as is]]></x:odd></p:ext></p:extLst></p:sld>`,
  ),
  'ppt/slides/_rels/slide1.xml.rels': strToU8(
    links(
      ['rId1', 'notesSlide', '../notesSlides/notesSlide1.xml'],
      ['rId2', 'chart', '../charts/chart1.xml'],
      ['rId3', 'image', '../media/image1.png'],
      ['rId7', 'hyperlink', 'https://example.com/?a=1&amp;b=2', ' TargetMode="External"'],
      ['rId8', 'image', '../../../../outside.png'],
    ),
  ),
  'ppt/notesSlides/notesSlide1.xml': strToU8(
    `${declaration}\n<p:notes xmlns:p="${main}"><!-- <said> --></p:notes>`,
  ),
  'ppt/charts/chart1.xml': strToU8(
    `${declaration}\n<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>`,
  ),
  'ppt/media/image1.PNG': Uint8Array.from({ length: 4096 }, (_, i) => (i * 37) ^ (i >> 3)),
};

/** The deck as a file, zipped by fflate so that no test trusts our own writer. */
export const deck = () =>
  zipSync(
    { ...parts, 'ppt/media/image1.PNG': [parts['ppt/media/image1.PNG'], { level: 0 }] },
    { mtime: new Date(2020, 1, 2, 3, 4, 6) },
  );
