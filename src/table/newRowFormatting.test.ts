// @vitest-environment jsdom
import type { Node as PMNode } from "prosemirror-model";
import { describe, expect, it } from "vitest";
import { documentXmlOf, makeDocx } from "../__testing__/docx";
import { posOfText, runCommand, select } from "../__testing__/editing";
import { importDocx } from "../docx/importDocx";
import type { SessionStore } from "../docx/session";
import { editorStateForSession } from "../editor/createEditor";
import {
  addColumnAfter,
  addColumnBefore,
  addRowAfter,
  addRowBefore,
  type TableCommand,
} from "./commands";

const run = (text: string, rPr = "") =>
  `<w:r>${rPr && `<w:rPr>${rPr}</w:rPr>`}<w:t>${text}</w:t></w:r>`;
const cell = (...blocks: string[]) => `<w:tc>${blocks.join("")}</w:tc>`;
const paragraph = (pPr: string, content = "", attrs = "") =>
  `<w:p${attrs}>${pPr && `<w:pPr>${pPr}</w:pPr>`}${content}</w:p>`;

/** A table whose first row repeats on each page */
const headedTable = (...rows: string[][]) =>
  tableXml(...rows).replace("<w:tr>", "<w:tr><w:trPr><w:tblHeader/></w:trPr>");

const tableXml = (...rows: string[][]) => {
  const grid = '<w:gridCol w:w="2000"/>'.repeat(rows[0].length);
  const body = rows.map((cells) => `<w:tr>${cells.join("")}</w:tr>`).join("");
  return `<w:tbl><w:tblGrid>${grid}</w:tblGrid>${body}</w:tbl><w:p/>`;
};

/** The document after the command ran with the caret in this text, and the row it added */
function added(
  body: string,
  text: string,
  command: TableCommand,
  row: number
): { doc: PMNode; session: SessionStore; cells: readonly PMNode[] } {
  const { doc, session } = importDocx(makeDocx(body));
  const opened = editorStateForSession({ doc, session });
  const next = runCommand(
    select(opened, posOfText(opened.doc, text)),
    command
  ).doc;
  return { doc: next, session, cells: next.child(0).child(row).children };
}

const pPrs = (cells: readonly PMNode[]) =>
  cells.map((each) => each.children.map((block) => block.attrs.pPr));

const RIGHT = '<w:jc w:val="right"/>';
const CENTER = '<w:jc w:val="center"/>';

describe("the paragraph a cell of a new row starts with", () => {
  const priced = tableXml(
    [
      cell(paragraph(CENTER, run("Item"))),
      cell(paragraph(CENTER, run("Price"))),
    ],
    [cell(paragraph("", run("Paper"))), cell(paragraph(RIGHT, run("100")))]
  );

  it("has the properties of the one above it, cell by cell", () => {
    const { doc, session, cells } = added(priced, "Paper", addRowAfter, 2);
    expect(pPrs(cells)).toEqual([[null], [`<w:pPr>${RIGHT}</w:pPr>`]]);
    expect(cells[1].child(0).attrs.format).toMatchObject({ align: "right" });
    expect(documentXmlOf(doc, session)).toContain(
      `<w:tc><w:p><w:pPr>${RIGHT}</w:pPr></w:p></w:tc></w:tr></w:tbl>`
    );
  });

  it("has those of the first row above a table's top", () => {
    const { cells } = added(priced, "Item", addRowBefore, 0);
    expect(pPrs(cells)).toEqual([
      [`<w:pPr>${CENTER}</w:pPr>`],
      [`<w:pPr>${CENTER}</w:pPr>`],
    ]);
  });

  it("is one, made like the first that holds text", () => {
    const body = tableXml([
      cell(
        paragraph(CENTER),
        paragraph(RIGHT, run("100")),
        paragraph("", run("note"))
      ),
      cell(paragraph(CENTER), paragraph(RIGHT)),
    ]);
    expect(pPrs(added(body, "100", addRowAfter, 1).cells)).toEqual([
      [`<w:pPr>${RIGHT}</w:pPr>`],
      [`<w:pPr>${CENTER}</w:pPr>`],
    ]);
  });

  it("stands outside the content control the one above it stands in", () => {
    const controlled =
      '<w:sdt><w:sdtPr><w:id w:val="4"/></w:sdtPr>' +
      `<w:sdtContent>${paragraph(RIGHT, run("100"))}</w:sdtContent></w:sdt>`;
    const { cells } = added(
      tableXml([cell(controlled, paragraph(""))]),
      "100",
      addRowAfter,
      1
    );
    expect(cells[0].children.map((block) => block.type.name)).toEqual([
      "paragraph",
    ]);
    expect(pPrs(cells)).toEqual([[`<w:pPr>${RIGHT}</w:pPr>`]]);
  });

  it("has those of the body row under it below the header", () => {
    const body = headedTable(
      [cell(paragraph(CENTER, run("Price")))],
      [cell(paragraph(RIGHT, run("100")))]
    );
    const expected = [[`<w:pPr>${RIGHT}</w:pPr>`]];
    expect(pPrs(added(body, "Price", addRowAfter, 1).cells)).toEqual(expected);
    expect(pPrs(added(body, "100", addRowBefore, 1).cells)).toEqual(expected);
  });

  it("is plain in a body row that has only the header to be made from", () => {
    const body = headedTable([cell(paragraph(CENTER, run("Price")))]);
    expect(pPrs(added(body, "Price", addRowAfter, 1).cells)).toEqual([[null]]);
  });

  it("has those of the header in one more header row", () => {
    const body = headedTable([cell(paragraph(CENTER, run("Price")))]);
    expect(pPrs(added(body, "Price", addRowBefore, 0).cells)).toEqual([
      [`<w:pPr>${CENTER}</w:pPr>`],
    ]);
  });

  it.each([
    ["starts no page", "<w:pageBreakBefore/>"],
    [
      "stands in no frame",
      '<w:framePr w:w="2000" w:hAnchor="page" w:x="900"/>',
    ],
    ["says nothing about frames overlapping", "<w:suppressOverlap/>"],
  ])("%s where the one above it does", (_which, placement) => {
    const body = tableXml([cell(paragraph(placement + RIGHT, run("100")))]);
    const { cells } = added(body, "100", addRowAfter, 1);
    expect(pPrs(cells)).toEqual([[`<w:pPr>${RIGHT}</w:pPr>`]]);
    expect(cells[0].child(0).attrs.format).not.toHaveProperty(
      "pageBreakBefore"
    );
  });

  it("carries none of the changes tracked on the one above it", () => {
    const change = 'w:id="1" w:author="A" w:date="2024-01-01T00:00:00Z"';
    const list = '<w:ilvl w:val="0"/><w:numId w:val="1"/>';
    const tracked =
      `<w:numPr>${list}<w:numberingChange ${change}/><w:ins ${change}/></w:numPr>${RIGHT}` +
      `<w:rPr><w:ins ${change}/><w:i/></w:rPr>` +
      `<w:pPrChange ${change}><w:pPr/></w:pPrChange>`;
    const bold = `<w:b/><w:rPrChange ${change}><w:rPr/></w:rPrChange>`;
    const body = tableXml([cell(paragraph(tracked, run("100", bold)))]);
    expect(pPrs(added(body, "100", addRowAfter, 1).cells)).toEqual([
      [
        `<w:pPr><w:numPr>${list}</w:numPr>${RIGHT}<w:rPr><w:b/></w:rPr></w:pPr>`,
      ],
    ]);
  });

  it("counts on in the list of the one above it", () => {
    const numbered =
      '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
    const body = tableXml([cell(paragraph(numbered, run("First")))]);
    expect(pPrs(added(body, "First", addRowAfter, 1).cells)).toEqual([
      [`<w:pPr>${numbered}</w:pPr>`],
    ]);
  });

  it("holds nothing the one above it held, and none of its names", () => {
    const comment = (edge: string) => `<w:commentRange${edge} w:id="0"/>`;
    const body = tableXml([
      cell(
        paragraph(
          RIGHT,
          comment("Start") + run("100") + comment("End"),
          ' w14:paraId="1EADBEEF"'
        )
      ),
    ]);
    const { cells } = added(body, "100", addRowAfter, 1);
    expect(cells[0].child(0).childCount).toBe(0);
    expect(cells[0].child(0).attrs).toMatchObject({
      pAttrs: null,
      srcId: null,
    });
  });
});

describe("the text formatting of a new cell", () => {
  const RED = '<w:color w:val="FF0000"/>';
  const BOLD = "<w:b/>";
  const mark = (rPr: string, pPr = "") =>
    `<w:pPr>${pPr}<w:rPr>${rPr}</w:rPr></w:pPr>`;

  /** The properties of the paragraph in the cell added below this one */
  const madeFrom = (content: string): unknown => {
    const body = tableXml([cell(content), cell(paragraph("", run("beside")))]);
    const { cells } = added(body, "beside", addRowAfter, 1);
    return cells[0].child(0).attrs.pPr;
  };

  it("is that of the first text of the cell above, and typed text wears it", () => {
    const body = tableXml([
      cell(
        paragraph("<w:rPr><w:i/></w:rPr>", run("100", RED) + run("$", BOLD)),
        paragraph("", run("note", BOLD))
      ),
    ]);
    const { doc, session } = importDocx(makeDocx(body));
    const opened = editorStateForSession({ doc, session });
    const next = runCommand(
      select(opened, posOfText(opened.doc, "100")),
      addRowAfter
    );
    expect(pPrs(next.doc.child(0).child(1).children)).toEqual([[mark(RED)]]);

    const typed = next.apply(next.tr.insertText("200"));
    expect(documentXmlOf(typed.doc, session)).toContain(
      `<w:tc><w:p>${mark(RED)}<w:r><w:rPr>${RED}</w:rPr><w:t xml:space="preserve">200</w:t></w:r></w:p></w:tc>`
    );
  });

  it.each([
    ["plain, whatever its mark says", mark(RED), run("100"), null],
    ["that of its mark where it is empty", mark(RED), "", mark(RED)],
    [
      "that of a run waiting to be filled where it holds no text",
      mark(RED),
      `<w:r><w:rPr>${BOLD}</w:rPr></w:r>`,
      mark(BOLD),
    ],
    [
      "not that of such a run inside a link",
      mark(RED),
      `<w:hyperlink w:anchor="here"><w:r><w:rPr>${BOLD}</w:rPr></w:r></w:hyperlink>`,
      mark(RED),
    ],
    [
      "that of the text beside a link",
      "",
      `<w:hyperlink w:anchor="here">${run("link", BOLD)}</w:hyperlink>${run("100", RED)}`,
      mark(RED),
    ],
    [
      "not that of a placeholder",
      mark(RED),
      '<w:sdt><w:sdtPr><w:id w:val="5"/><w:showingPlcHdr/></w:sdtPr>' +
        `<w:sdtContent>${run("Amount", BOLD)}</w:sdtContent></w:sdt>`,
      mark(RED),
    ],
  ])("is %s", (_which, pPr, content, expected) => {
    expect(madeFrom(`<w:p>${pPr}${content}</w:p>`)).toBe(expected);
  });

  it("is not that of a placeholder standing for whole paragraphs", () => {
    const placeholder =
      '<w:sdt><w:sdtPr><w:id w:val="5"/><w:showingPlcHdr/></w:sdtPr>' +
      `<w:sdtContent>${paragraph("", run("Amount", BOLD))}</w:sdtContent></w:sdt>`;
    expect(madeFrom(placeholder + paragraph("", run("100", RED)))).toBe(
      mark(RED)
    );
  });

  it("is that of the header in one more header row, and plain in a body row", () => {
    const headed = headedTable([cell(paragraph(CENTER, run("Price", BOLD)))]);
    expect(pPrs(added(headed, "Price", addRowBefore, 0).cells)).toEqual([
      [mark(BOLD, CENTER)],
    ]);
    expect(pPrs(added(headed, "Price", addRowAfter, 1).cells)).toEqual([
      [null],
    ]);
  });

  it.each([
    ["after", addColumnAfter, 1],
    ["before", addColumnBefore, 0],
  ])("is that of the cell beside it in a column added %s", (_, command, at) => {
    const body = tableXml(
      [cell(paragraph(CENTER, run("Price", BOLD)))],
      [cell(paragraph(RIGHT, run("100", RED)))],
      [cell(paragraph("", run("200")))]
    );
    const { doc } = added(body, "Price", command, 0);
    const column = doc.child(0).children.map((each) => each.child(at));
    expect(pPrs(column)).toEqual([[mark(BOLD)], [mark(RED)], [null]]);
  });
});
