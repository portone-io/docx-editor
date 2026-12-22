/**
 * Builds a contract with the bookmarks a word processor leaves in one: an empty pair opening a
 * heading, a pair around a clause's words, a pair between two letters of a word, a pair running
 * from one paragraph into the next and pairs around a term, a commented one among them. The same
 * document without them is what an edit is put beside.
 */

import { unzipSync, zipSync } from "fflate";

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

const run = (text: string, rPr = "") =>
  `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;

const paragraph = (align: string, ...content: string[]) =>
  `<w:p><w:pPr><w:jc w:val="${align}"/></w:pPr>${content.join("")}</w:p>`;

const start = (id: number) =>
  `<w:bookmarkStart w:id="${id}" w:name="_Ref${id}"/>`;
const end = (id: number) => `<w:bookmarkEnd w:id="${id}"/>`;

const commented = (text: string) =>
  `<w:commentRangeStart w:id="0"/>${run(text)}<w:commentRangeEnd w:id="0"/>`;

const BODY = [
  paragraph("left", run("Opening line.")),
  paragraph("center", start(1), end(1), run("Heading words", "<w:b/>")),
  paragraph("right", start(2), run("Clause words", "<w:i/>"), end(2)),
  paragraph("left", run("Split wo"), start(3), end(3), run("rd here")),
  paragraph("left", run("Range "), start(4), run("opens")),
  paragraph("center", run("closes"), end(4), run(" here")),
  paragraph("left", start(5), run("Wrapped title"), end(5)),
  paragraph(
    "left",
    run("Text with a "),
    start(6),
    run("defined term"),
    end(6),
    run(" inside")
  ),
  paragraph(
    "left",
    run("Some "),
    start(7),
    commented("noted words"),
    end(7),
    run(" stand")
  ),
  paragraph("left", run("Closing line.")),
].join("");

export function bookmarkFixture(
  base: Uint8Array,
  { marked }: { marked: boolean }
): Uint8Array {
  const parts = unzipSync(base);
  const body = marked ? BODY : BODY.replace(/<w:bookmark[^>]*>/g, "");
  parts["word/document.xml"] = new TextEncoder().encode(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<w:document xmlns:w="${W_NS}"><w:body>${body}</w:body></w:document>`
  );
  return zipSync(parts);
}
