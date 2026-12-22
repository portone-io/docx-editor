/**
 * Builds a document of small tables, each ending in a cell the Tab key meets differently, over the
 * package of a fixture that already declares its footnotes and its lists.
 */

import { unzipSync, zipSync } from "fflate";

const W_NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

const paragraph = (text: string, pPr = "", after = "") =>
  `<w:p>${pPr}<w:r><w:t xml:space="preserve">${text}</w:t></w:r>${after}</w:p>`;

const cell = (content: string) =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${content}</w:tc>`;

const row = (first: string, second: string, trPr = "") =>
  `<w:tr>${trPr}${cell(first)}${cell(second)}</w:tr>`;

const table = (...rows: string[]) =>
  '<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:tblBorders>' +
  '<w:top w:val="single" w:sz="4"/><w:left w:val="single" w:sz="4"/>' +
  '<w:bottom w:val="single" w:sz="4"/><w:right w:val="single" w:sz="4"/>' +
  '<w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/>' +
  "</w:tblBorders></w:tblPr>" +
  '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
  `${rows.join("")}</w:tbl>`;

const NUMBERED =
  '<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>';

const BODY = [
  paragraph("Opening", "", '<w:r><w:footnoteReference w:id="1"/></w:r>'),
  table(
    row(paragraph("Plain first"), paragraph("Plain second")),
    row(paragraph("Plain third"), paragraph("Plain last"))
  ),
  paragraph("Between"),
  table(row(paragraph("List first"), paragraph("List last", NUMBERED))),
  paragraph("Between"),
  '<w:sdt><w:sdtPr><w:id w:val="31"/><w:lock w:val="sdtContentLocked"/></w:sdtPr><w:sdtContent>' +
    table(row(paragraph("Locked first"), paragraph("Locked last"))) +
    "</w:sdtContent></w:sdt>",
  paragraph("Between"),
  table(
    row(
      paragraph("Outer first"),
      paragraph("Outer last") +
        table(row(paragraph("Inner first"), paragraph("Inner last"))) +
        "<w:p/>"
    )
  ),
  paragraph("Between"),
  table(
    row(
      paragraph("Heading first"),
      paragraph("Heading last"),
      "<w:trPr><w:tblHeader/></w:trPr>"
    )
  ),
  paragraph("Closing"),
].join("");

const FOOTNOTES =
  `<w:footnotes ${W_NS}>` +
  '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
  '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>' +
  '<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r>' +
  '<w:r><w:t xml:space="preserve"> A note holding a table.</w:t></w:r></w:p>' +
  table(row(paragraph("Note first"), paragraph("Note last"))) +
  "<w:p/></w:footnote></w:footnotes>";

export function tableTabFixture(base: Uint8Array): Uint8Array {
  const parts = unzipSync(base);
  const encoder = new TextEncoder();
  parts["word/document.xml"] = encoder.encode(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<w:document ${W_NS}><w:body>${BODY}` +
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
      '<w:pgMar w:top="1134" w:right="1247" w:bottom="1304" w:left="1361" w:header="567" w:footer="652" w:gutter="0"/>' +
      "</w:sectPr></w:body></w:document>"
  );
  parts["word/footnotes.xml"] = encoder.encode(FOOTNOTES);
  return zipSync(parts);
}
