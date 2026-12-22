// @vitest-environment jsdom
import type { Node as PMNode } from "prosemirror-model";
import { EditorState } from "prosemirror-state";
import { fixTables } from "prosemirror-tables";
import { describe, expect, it } from "vitest";
import { fixtureNames, readFixture } from "../__testing__/docx";
import { parseXml } from "../ooxml/xml";
import { docxSchema } from "../schema";
import {
  type FormattingContext,
  NO_FORMATTING,
  readStyles,
} from "./formatting";
import { importDocx } from "./importDocx";
import { NO_IMPORT_SOURCES } from "./importParagraph";
import { buildTable } from "./importTable";

const W_NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

/** The single element a fragment holds */
function element(xml: string): Element {
  const wrapped = parseXml(`<w:wrap ${W_NS}>${xml}</w:wrap>`);
  const el = wrapped.documentElement.firstElementChild;
  if (!el) throw new Error("no element");
  return el;
}

/** Moves a single XML fragment into a table node */
function table(xml: string): PMNode | null {
  return buildTable(element(xml), null);
}

function requireTable(xml: string): PMNode {
  const node = table(xml);
  if (!node) throw new Error("the table could not be modelled");
  return node;
}

/** The formatting hierarchy of a document whose styles.xml holds these style definitions */
function formattingOf(
  styles: string,
  defaultTableStyleId: string | null = null
): FormattingContext {
  return {
    ...NO_FORMATTING,
    styles: readStyles(parseXml(`<w:styles ${W_NS}>${styles}</w:styles>`)),
    defaultTableStyleId,
  };
}

/** Moves a fragment into a table node with the styles of a styles.xml underneath it */
function styledTable(
  xml: string,
  styles: string,
  defaultTableStyleId: string | null = null
): PMNode {
  const node = buildTable(
    element(xml),
    null,
    NO_IMPORT_SOURCES,
    formattingOf(styles, defaultTableStyleId)
  );
  if (!node) throw new Error("the table could not be modelled");
  return node;
}

/** A picture that records the `horizontal x vertical` merge counts for each row */
function spans(node: PMNode): string[] {
  const rows: string[] = [];
  node.forEach((row) => {
    const cells: string[] = [];
    row.forEach((cell) => {
      cells.push(`${cell.attrs.colspan}x${cell.attrs.rowspan}`);
    });
    rows.push(cells.join(" "));
  });
  return rows;
}

function texts(node: PMNode): string[] {
  const rows: string[] = [];
  node.forEach((row) => {
    const cells: string[] = [];
    row.forEach((cell) => {
      cells.push(cell.textContent);
    });
    rows.push(cells.join("|"));
  });
  return rows;
}

const grid = (...cols: number[]) =>
  `<w:tblGrid>${cols.map((w) => `<w:gridCol w:w="${w}"/>`).join("")}</w:tblGrid>`;

/** A single `<w:tc>`. Takes a tcPr fragment and some text */
const cell = (tcPr: string, text = "") =>
  `<w:tc>${tcPr ? `<w:tcPr>${tcPr}</w:tcPr>` : ""}` +
  `<w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;

const row = (...cells: string[]) => `<w:tr>${cells.join("")}</w:tr>`;

describe("gridSpan", () => {
  it("moves the horizontal merge count over to colspan", () => {
    const node = requireTable(
      "<w:tbl>" +
        grid(1000, 1000, 1000) +
        row(cell('<w:gridSpan w:val="2"/>', "wide cell"), cell("", "single")) +
        row(cell("", "a"), cell("", "b"), cell("", "c")) +
        "</w:tbl>"
    );
    expect(spans(node)).toEqual(["2x1 1x1", "1x1 1x1 1x1"]);
    expect(texts(node)).toEqual(["wide cell|single", "a|b|c"]);
  });
});

describe("vMerge", () => {
  it("counts it as the rowspan of the restart cell and builds no continuation cells", () => {
    const node = requireTable(
      "<w:tbl>" +
        grid(1000, 1000) +
        row(
          cell('<w:vMerge w:val="restart"/>', "PartyB"),
          cell("", "Company")
        ) +
        row(cell("<w:vMerge/>"), cell("", "Address")) +
        row(cell("<w:vMerge/>"), cell("", "Contact")) +
        "</w:tbl>"
    );
    expect(spans(node)).toEqual(["1x3 1x1", "1x1", "1x1"]);
    expect(texts(node)).toEqual(["PartyB|Company", "Address", "Contact"]);
  });

  it("a val of continue is a continuation cell too", () => {
    const node = requireTable(
      "<w:tbl>" +
        grid(1000, 1000) +
        row(cell('<w:vMerge w:val="restart"/>', "top"), cell("", "a")) +
        row(cell('<w:vMerge w:val="continue"/>'), cell("", "b")) +
        "</w:tbl>"
    );
    expect(spans(node)).toEqual(["1x2 1x1", "1x1"]);
  });

  it("a merge can break and start again in the same column", () => {
    const node = requireTable(
      "<w:tbl>" +
        grid(1000, 1000) +
        row(cell('<w:vMerge w:val="restart"/>', "first"), cell("", "a")) +
        row(cell("<w:vMerge/>"), cell("", "b")) +
        row(cell('<w:vMerge w:val="restart"/>', "second"), cell("", "c")) +
        row(cell("<w:vMerge/>"), cell("", "d")) +
        "</w:tbl>"
    );
    expect(spans(node)).toEqual(["1x2 1x1", "1x1", "1x2 1x1", "1x1"]);
    expect(texts(node)).toEqual(["first|a", "b", "second|c", "d"]);
  });

  it("a horizontal merge and a vertical merge can overlap on one cell", () => {
    const node = requireTable(
      "<w:tbl>" +
        grid(1000, 1000, 1000) +
        row(
          cell(
            '<w:gridSpan w:val="2"/><w:vMerge w:val="restart"/>',
            "wide and tall"
          ),
          cell("", "a")
        ) +
        row(cell('<w:gridSpan w:val="2"/><w:vMerge/>'), cell("", "b")) +
        "</w:tbl>"
    );
    expect(spans(node)).toEqual(["2x2 1x1", "1x1"]);
  });
});

describe("a row that departs from the table's own properties", () => {
  const TBL_PR_EX =
    '<w:tblPrEx><w:tblBorders><w:top w:val="none"/></w:tblBorders></w:tblPrEx>';

  it("stays editable and holds on to the tblPrEx as it is", () => {
    const node = requireTable(
      "<w:tbl>" +
        grid(1000) +
        `<w:tr>${TBL_PR_EX}<w:trPr><w:cantSplit w:val="0"/></w:trPr>` +
        cell("", "a") +
        "</w:tr></w:tbl>"
    );
    expect(texts(node)).toEqual(["a"]);
    expect(node.child(0).attrs.tblPrEx).toBe(TBL_PR_EX);
    expect(node.child(0).attrs.trPr).toBe(
      '<w:trPr><w:cantSplit w:val="0"/></w:trPr>'
    );
  });

  it("a row without one carries no fragment", () => {
    const node = requireTable(
      "<w:tbl>" + grid(1000) + row(cell("", "a")) + "</w:tbl>"
    );
    expect(node.child(0).attrs.tblPrEx).toBeNull();
  });
});

describe("a cell wrapped in a content control", () => {
  const sdt = (inner: string, pr = '<w:sdtPr><w:id w:val="7"/></w:sdtPr>') =>
    `<w:sdt>${pr}<w:sdtContent>${inner}</w:sdtContent></w:sdt>`;

  it("unwraps the cell and holds on to the wrapper", () => {
    const node = requireTable(
      "<w:tbl>" +
        grid(1000, 1000) +
        `<w:tr>${sdt(cell("", "value"))}${cell("", "a")}</w:tr>` +
        "</w:tbl>"
    );
    expect(texts(node)).toEqual(["value|a"]);
    expect(spans(node)).toEqual(["1x1 1x1"]);
    expect(node.child(0).child(0).attrs.sdtPrefix).toBe(
      '<w:sdt><w:sdtPr><w:id w:val="7"/></w:sdtPr>'
    );
    // The cell next to it was never wrapped
    expect(node.child(0).child(1).attrs.sdtPrefix).toBeNull();
  });

  it("the wrapper's own attributes and its sdtEndPr come along", () => {
    const prefix =
      '<w:sdt id="7"><w:sdtPr><w:id w:val="7"/></w:sdtPr>' +
      "<w:sdtEndPr><w:rPr/></w:sdtEndPr>";
    const node = requireTable(
      "<w:tbl>" +
        grid(1000) +
        `<w:tr>${prefix}<w:sdtContent>${cell("", "value")}` +
        "</w:sdtContent></w:sdt></w:tr></w:tbl>"
    );
    expect(node.child(0).child(0).attrs.sdtPrefix).toBe(prefix);
  });

  it("a wrapper that shuts its contents leaves the cell locked", () => {
    const locked =
      '<w:sdtPr><w:id w:val="7"/><w:lock w:val="sdtContentLocked"/></w:sdtPr>';
    const node = requireTable(
      "<w:tbl>" +
        grid(1000, 1000) +
        `<w:tr>${sdt(cell("", "value"), locked)}${sdt(cell("", "a"))}</w:tr>` +
        "</w:tbl>"
    );
    expect(node.child(0).child(0).attrs.sdtContentsLocked).toBe(true);
    // A control that says nothing about its contents leaves the cell editable
    expect(node.child(0).child(1).attrs.sdtContentsLocked).toBe(false);
  });

  it("a merge count inside the wrapper is read the same way", () => {
    const node = requireTable(
      "<w:tbl>" +
        grid(1000, 1000) +
        `<w:tr>${sdt(cell('<w:gridSpan w:val="2"/>', "wide"))}</w:tr>` +
        "</w:tbl>"
    );
    expect(spans(node)).toEqual(["2x1"]);
  });

  /**
   * The cell that starts a vertical merge is a cell of the model in its own right, and the export
   * puts its wrapper back around it, so the table need not be preserved
   */
  it("a cell that starts a vertical merge keeps its wrapper", () => {
    const node = requireTable(
      "<w:tbl>" +
        grid(1000, 1000) +
        `<w:tr>${sdt(cell('<w:vMerge w:val="restart"/>', "top"))}${cell("", "a")}</w:tr>` +
        row(cell("<w:vMerge/>"), cell("", "b")) +
        "</w:tbl>"
    );
    expect(spans(node)).toEqual(["1x2 1x1", "1x1"]);
    expect(node.child(0).child(0).attrs.sdtPrefix).toBe(
      '<w:sdt><w:sdtPr><w:id w:val="7"/></w:sdtPr>'
    );
  });
});

describe("a row wrapped in a content control", () => {
  const sdt = (inner: string, pr = '<w:sdtPr><w:id w:val="8"/></w:sdtPr>') =>
    `<w:sdt>${pr}<w:sdtContent>${inner}</w:sdtContent></w:sdt>`;

  it("unwraps the row and holds on to the wrapper", () => {
    const node = requireTable(
      "<w:tbl>" +
        grid(1000, 1000) +
        sdt(row(cell("", "wrapped"), cell("", "beside"))) +
        row(cell("", "plain"), cell("", "next")) +
        "</w:tbl>"
    );
    expect(texts(node)).toEqual(["wrapped|beside", "plain|next"]);
    expect(node.child(0).attrs.sdtPrefix).toBe(
      '<w:sdt><w:sdtPr><w:id w:val="8"/></w:sdtPr>'
    );
    // The row below it was never wrapped
    expect(node.child(1).attrs.sdtPrefix).toBeNull();
    // What the control says about the row rides on the row, never on its cells
    expect(node.child(0).child(0).attrs.sdtPrefix).toBeNull();
  });

  it("a wrapper that shuts its contents leaves the row locked", () => {
    const locked =
      '<w:sdtPr><w:id w:val="8"/><w:lock w:val="sdtContentLocked"/></w:sdtPr>';
    const node = requireTable(
      "<w:tbl>" +
        grid(1000) +
        sdt(row(cell("", "shut")), locked) +
        sdt(row(cell("", "open"))) +
        "</w:tbl>"
    );
    expect(node.child(0).attrs.sdtContentsLocked).toBe(true);
    expect(node.child(0).attrs.sdtDeletionLocked).toBe(true);
    // A control that says nothing about its contents leaves the row editable
    expect(node.child(1).attrs.sdtContentsLocked).toBe(false);
  });

  it("a row control and a cell control inside it are each carried by their own node", () => {
    const cellPr = '<w:sdtPr><w:id w:val="9"/></w:sdtPr>';
    const node = requireTable(
      "<w:tbl>" +
        grid(1000) +
        sdt(`<w:tr>${sdt(cell("", "both"), cellPr)}</w:tr>`) +
        "</w:tbl>"
    );
    expect(node.child(0).attrs.sdtPrefix).toBe(
      '<w:sdt><w:sdtPr><w:id w:val="8"/></w:sdtPr>'
    );
    expect(node.child(0).child(0).attrs.sdtPrefix).toBe(`<w:sdt>${cellPr}`);
  });

  it("a merge the wrapped row starts is read the same way", () => {
    const node = requireTable(
      "<w:tbl>" +
        grid(1000, 1000) +
        sdt(row(cell('<w:vMerge w:val="restart"/>', "top"), cell("", "a"))) +
        row(cell("<w:vMerge/>"), cell("", "b")) +
        "</w:tbl>"
    );
    expect(spans(node)).toEqual(["1x2 1x1", "1x1"]);
    expect(node.child(0).attrs.sdtPrefix).toBe(
      '<w:sdt><w:sdtPr><w:id w:val="8"/></w:sdtPr>'
    );
  });
});

describe("a row control we could not write back out is left preserved", () => {
  const wrapping = (inner: string, ...cols: number[]) =>
    `<w:tbl>${grid(...(cols.length > 0 ? cols : [1000]))}${inner}</w:tbl>`;

  it.each([
    /** The single-row reading of §17.5.2.35 (`spec/notes/contentControls.md`) */
    [
      "an sdtContent holding two rows",
      wrapping(
        "<w:sdt><w:sdtPr/><w:sdtContent>" +
          row(cell("", "a")) +
          row(cell("", "b")) +
          "</w:sdtContent></w:sdt>"
      ),
    ],
    // One row, two wrappers asking to hang on it: the outer one has nowhere to go
    [
      "a row control holding another row control",
      wrapping(
        "<w:sdt><w:sdtPr/><w:sdtContent>" +
          `<w:sdt><w:sdtPr/><w:sdtContent>${row(cell("", "a"))}</w:sdtContent></w:sdt>` +
          "</w:sdtContent></w:sdt>"
      ),
    ],
    [
      "a row control with no sdtPr",
      wrapping(
        `<w:sdt><w:sdtContent>${row(cell("", "a"))}</w:sdtContent></w:sdt>`
      ),
    ],
    [
      "a row control whose sdtContent carries an attribute of its own",
      wrapping(
        `<w:sdt><w:sdtPr/><w:sdtContent w:val="1">${row(cell("", "a"))}</w:sdtContent></w:sdt>`
      ),
    ],
    /**
     * Such a row is no row of the model at all - every cell of it is recreated on export from the
     * cell the merge started at - so there is nothing left for the wrapper to hang on
     */
    [
      "a control around a row that only continues a vertical merge",
      wrapping(
        row(cell('<w:vMerge w:val="restart"/>', "top")) +
          `<w:sdt><w:sdtPr/><w:sdtContent>${row(cell("<w:vMerge/>"))}</w:sdtContent></w:sdt>`
      ),
    ],
  ])("%s", (_name, xml) => {
    expect(table(xml)).toBeNull();
  });
});

describe("a content control we could not write back out is left preserved", () => {
  const wrapping = (inner: string, ...cols: number[]) =>
    `<w:tbl>${grid(...(cols.length > 0 ? cols : [1000]))}<w:tr>${inner}</w:tr></w:tbl>`;

  it.each([
    [
      "an sdt with no sdtPr",
      wrapping(
        `<w:sdt><w:sdtContent>${cell("", "value")}</w:sdtContent></w:sdt>`
      ),
    ],
    [
      "an sdtContent holding two cells",
      wrapping(
        "<w:sdt><w:sdtPr/><w:sdtContent>" +
          cell("", "a") +
          cell("", "b") +
          "</w:sdtContent></w:sdt>",
        1000,
        1000
      ),
    ],
    [
      "an sdtContent carrying an attribute of its own",
      wrapping(
        `<w:sdt><w:sdtPr/><w:sdtContent w:val="1">${cell("", "value")}</w:sdtContent></w:sdt>`
      ),
    ],
    [
      "an sdt with another element behind its sdtContent",
      wrapping(
        `<w:sdt><w:sdtPr/><w:sdtContent>${cell("", "value")}</w:sdtContent><w:sdtEndPr/></w:sdt>`
      ),
    ],
    // Such a cell is not modelled at all but created fresh on export, wrapper and all
    [
      "a wrapped cell that continues a vertical merge",
      "<w:tbl>" +
        grid(1000) +
        row(cell('<w:vMerge w:val="restart"/>', "top")) +
        "<w:tr><w:sdt><w:sdtPr/><w:sdtContent>" +
        cell("<w:vMerge/>") +
        "</w:sdtContent></w:sdt></w:tr>" +
        "</w:tbl>",
    ],
  ])("%s", (_name, xml) => {
    expect(table(xml)).toBeNull();
  });
});

/**
 * `w:tbl` and `w:tr` have no node to keep a stranger in, so what `docx/importPolicy` calls
 * invisible there rides on the child before it rather than standing the whole table down.
 */
describe("a marker standing between a table's own children", () => {
  const BOOKMARK_START =
    '<w:bookmarkStart w:id="1" w:name="b" w:colFirst="0" w:colLast="0"/>';
  const BOOKMARK_END = '<w:bookmarkEnd w:id="1"/>';

  it("a row-level bookmark rides on the cells around it instead of preserving the table", () => {
    const node = requireTable(
      "<w:tbl>" +
        grid(1000, 1000) +
        `<w:tr>${BOOKMARK_START}${cell("", "a")}${cell("", "b")}${BOOKMARK_END}</w:tr>` +
        "</w:tbl>"
    );
    const row = node.child(0);

    expect(node.type.name).toBe("table");
    expect(row.attrs.leadingXml).toBe(BOOKMARK_START);
    expect(row.child(0).attrs.trailingXml).toBeNull();
    expect(row.child(1).attrs.trailingXml).toBe(BOOKMARK_END);
  });

  it("a marker between two cells rides on the cell before it", () => {
    const node = requireTable(
      "<w:tbl>" +
        grid(1000, 1000) +
        `<w:tr>${cell("", "a")}${BOOKMARK_START}${cell("", "b")}</w:tr>` +
        "</w:tbl>"
    );
    const row = node.child(0);

    expect(row.child(0).attrs.trailingXml).toBe(BOOKMARK_START);
    expect(row.child(1).attrs.trailingXml).toBeNull();
  });

  it("a table-level bookmark rides on the table and on the row before it", () => {
    const node = requireTable(
      "<w:tbl>" +
        grid(1000) +
        BOOKMARK_START +
        row(cell("", "a")) +
        BOOKMARK_END +
        row(cell("", "b")) +
        "</w:tbl>"
    );

    expect(node.attrs.leadingXml).toBe(BOOKMARK_START);
    expect(node.child(0).attrs.trailingXml).toBe(BOOKMARK_END);
    expect(node.child(1).attrs.trailingXml).toBeNull();
  });

  it("keeps a run of them together, in the order they stood in", () => {
    const node = requireTable(
      "<w:tbl>" +
        grid(1000) +
        `<w:tr>${cell("", "a")}${BOOKMARK_END}${BOOKMARK_START}</w:tr>` +
        "</w:tbl>"
    );

    expect(node.child(0).child(0).attrs.trailingXml).toBe(
      BOOKMARK_END + BOOKMARK_START
    );
  });

  it("a marker beside a continued merge cell is kept with that cell", () => {
    const node = requireTable(
      "<w:tbl>" +
        grid(1000, 1000) +
        row(cell('<w:vMerge w:val="restart"/>', "top"), cell("", "b1")) +
        `<w:tr>${cell("<w:vMerge/>")}${BOOKMARK_END}${cell("", "b2")}</w:tr>` +
        "</w:tbl>"
    );

    expect(node.child(0).child(0).attrs).toMatchObject({
      rowspan: 2,
      trailingXml: null,
      continuedCells: [
        { row: node.child(1).attrs.key, column: 0, trailingXml: BOOKMARK_END },
      ],
    });
  });

  it("a customXml block inside a cell is a hidden or visible raw block by its policy", () => {
    const node = requireTable(
      "<w:tbl>" +
        grid(1000) +
        "<w:tr><w:tc>" +
        '<w:customXml w:uri="urn:x" w:element="e"><w:p/></w:customXml>' +
        BOOKMARK_START +
        "</w:tc></w:tr></w:tbl>"
    );
    const blocks = node.child(0).child(0).children;

    expect(
      blocks.map((block) => [block.type.name, block.attrs.display])
    ).toEqual([
      ["rawBlock", "chip"],
      ["rawBlock", "hidden"],
    ]);
    expect(blocks[1].attrs.guarded).toBe(true);
  });
});

describe("a table that cannot be modelled is left preserved", () => {
  it.each([
    [
      "a vMerge with no cell to continue from",
      "<w:tbl>" + grid(1000) + row(cell("<w:vMerge/>")) + "</w:tbl>",
    ],
    [
      "a vMerge whose merge width does not line up",
      "<w:tbl>" +
        grid(1000, 1000) +
        row(cell('<w:gridSpan w:val="2"/><w:vMerge w:val="restart"/>', "top")) +
        row(cell("<w:vMerge/>"), cell("", "a")) +
        "</w:tbl>",
    ],
    [
      "a table whose grid and cell counts do not match",
      "<w:tbl>" +
        grid(1000, 1000, 1000) +
        row(cell("", "a"), cell("", "b")) +
        "</w:tbl>",
    ],
    [
      "a table whose rows have different cell counts",
      "<w:tbl>" +
        row(cell("", "a"), cell("", "b")) +
        row(cell("", "c")) +
        "</w:tbl>",
    ],
    [
      "a row with not a single cell to build",
      "<w:tbl>" +
        grid(1000) +
        row(cell('<w:vMerge w:val="restart"/>', "top")) +
        row("<w:tc><w:tcPr><w:vMerge/></w:tcPr></w:tc>") +
        "</w:tbl>",
    ],
    [
      "a table with an unknown element among the table's children",
      "<w:tbl>" +
        grid(1000) +
        "<w:sdt><w:sdtContent/></w:sdt>" +
        row(cell("", "a")) +
        "</w:tbl>",
    ],
    [
      "a table with an unknown element inside a row",
      "<w:tbl>" +
        grid(1000) +
        "<w:tr><w:customXml/>" +
        cell("", "a") +
        "</w:tr>" +
        "</w:tbl>",
    ],
    ["a table with no rows", "<w:tbl>" + grid(1000) + "</w:tbl>"],
  ])("%s", (_name, xml) => {
    expect(table(xml)).toBeNull();
  });
});

describe("a block inside a cell that cannot be modelled", () => {
  it("a nested table holds on to its original XML as it is", () => {
    const nested =
      '<w:tbl><w:tblGrid><w:gridCol w:w="500"/></w:tblGrid>' +
      "<w:tr><w:tc><w:p><w:r><w:t>inner</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";
    const node = requireTable(
      "<w:tbl>" +
        grid(1000) +
        `<w:tr><w:tc><w:p><w:r><w:t>outer</w:t></w:r></w:p>${nested}</w:tc></w:tr>` +
        "</w:tbl>"
    );
    const cellNode = node.child(0).child(0);
    expect(cellNode.childCount).toBe(2);
    expect(cellNode.child(1).type.name).toBe("rawBlock");
    expect(cellNode.child(1).attrs.xml).toBe(nested);
    expect(cellNode.child(1).attrs.name).toBe("w:tbl");
  });
});

describe("table width and grid", () => {
  it("discards a percentage that overflows when converted to fiftieths", () => {
    const width = `1${"0".repeat(307)}%`;
    const node = requireTable(
      `<w:tbl><w:tblPr><w:tblW w:type="pct" w:w="${width}"/></w:tblPr>` +
        grid(1000) +
        row(cell(`<w:tcW w:type="pct" w:w="${width}"/>`, "a")) +
        "</w:tbl>"
    );
    expect(node.attrs.tblW).toBeNull();
    expect(node.child(0).child(0).attrs.tcW).toBeNull();
  });

  it.each(["dxa", "pct", "auto", "nil"])(
    "lets an explicit percentage override %s on table and cell widths",
    (type) => {
      const node = requireTable(
        `<w:tbl><w:tblPr><w:tblW w:type="${type}" w:w="50%"/></w:tblPr>` +
          grid(1000) +
          row(cell(`<w:tcW w:type="${type}" w:w="50%"/>`, "a")) +
          "</w:tbl>"
      );
      expect(node.attrs.tblW).toEqual({ type: "pct", fiftieths: 2500 });
      expect(node.child(0).child(0).attrs.tcW).toEqual({
        type: "pct",
        fiftieths: 2500,
      });
    }
  );

  it("reads tblW and tcW as a structure", () => {
    const node = requireTable(
      "<w:tbl>" +
        '<w:tblPr><w:tblW w:type="dxa" w:w="6500"/></w:tblPr>' +
        grid(1000, 5500) +
        row(cell('<w:tcW w:type="dxa" w:w="1000"/>', "a"), cell("", "b")) +
        "</w:tbl>"
    );
    expect(node.attrs.tblW).toEqual({ type: "dxa", twips: 6500 });
    expect(node.attrs.gridCols).toEqual([1000, 5500]);
    expect(node.child(0).child(0).attrs.tcW).toEqual({
      type: "dxa",
      twips: 1000,
    });
    // A cell with no tcW is null
    expect(node.child(0).child(1).attrs.tcW).toBeNull();
  });

  it("normalizes percentage widths to a single unit of a fiftieth of a percent", () => {
    const pct = (value: string) =>
      requireTable(
        "<w:tbl>" +
          `<w:tblPr><w:tblW w:type="pct" w:w="${value}"/></w:tblPr>` +
          grid(100) +
          row(cell("", "a")) +
          "</w:tbl>"
      ).attrs.tblW;
    expect(pct("100%")).toEqual({ type: "pct", fiftieths: 5000 });
    expect(pct("5000")).toEqual({ type: "pct", fiftieths: 5000 });
    expect(pct("50%")).toEqual({ type: "pct", fiftieths: 2500 });
  });

  it("reads the widths that leave the size to the layout, number and all", () => {
    const width = (attrs: string) =>
      requireTable(
        "<w:tbl>" +
          `<w:tblPr><w:tblW ${attrs}/></w:tblPr>` +
          grid(1000) +
          row(cell("", "a")) +
          "</w:tbl>"
      ).attrs.tblW;
    // Whatever number stands beside `auto` or `nil` says nothing, so it is not carried around
    expect(width('w:type="auto" w:w="0"')).toEqual({ type: "auto" });
    expect(width('w:type="auto" w:w="5000"')).toEqual({ type: "auto" });
    expect(width('w:type="nil" w:w="0"')).toEqual({ type: "nil" });
  });

  it("an unrecognized width is null, so the original goes back out unchanged", () => {
    const node = requireTable(
      "<w:tbl>" +
        '<w:tblPr><w:tblW w:type="oddValue" w:w="10"/></w:tblPr>' +
        grid(100) +
        row(cell("", "a")) +
        "</w:tbl>"
    );
    expect(node.attrs.tblW).toBeNull();
    expect(node.attrs.tblPr).toContain("oddValue");
  });

  it("does not count revision markup in tblGrid as a column width", () => {
    const node = requireTable(
      "<w:tbl>" +
        '<w:tblGrid><w:gridCol w:w="1000"/>' +
        '<w:tblGridChange w:id="0"><w:tblGrid><w:gridCol w:w="900"/>' +
        "</w:tblGrid></w:tblGridChange></w:tblGrid>" +
        row(cell("", "a")) +
        "</w:tbl>"
    );
    expect(node.attrs.gridCols).toEqual([1000]);
  });

  it("keeps the grid revision markup verbatim", () => {
    const node = requireTable(
      "<w:tbl>" +
        '<w:tblGrid><w:gridCol w:w="1000"/>' +
        '<w:tblGridChange w:id="0"><w:tblGrid><w:gridCol w:w="900"/>' +
        "</w:tblGrid></w:tblGridChange></w:tblGrid>" +
        row(cell("", "a")) +
        "</w:tbl>"
    );
    expect(node.attrs.gridChange).toBe(
      '<w:tblGridChange w:id="0"><w:tblGrid><w:gridCol w:w="900"/>' +
        "</w:tblGrid></w:tblGridChange>"
    );
  });

  it("a table with no revision markup carries none", () => {
    const node = requireTable(
      "<w:tbl>" + grid(1000) + row(cell("", "a")) + "</w:tbl>"
    );
    expect(node.attrs.gridChange).toBeNull();
  });
});

describe("table formatting", () => {
  const bordered =
    "<w:tblBorders>" +
    '<w:top w:val="single" w:sz="4" w:color="000000"/>' +
    '<w:bottom w:val="single" w:sz="4" w:color="000000"/>' +
    '<w:left w:val="single" w:sz="4" w:color="000000"/>' +
    '<w:right w:val="single" w:sz="4" w:color="000000"/>' +
    '<w:insideH w:val="single" w:sz="8" w:color="FF0000"/>' +
    '<w:insideV w:val="single" w:sz="8" w:color="00FF00"/>' +
    "</w:tblBorders>";

  it("reads the table borders, alignment and indent", () => {
    const node = requireTable(
      "<w:tbl>" +
        `<w:tblPr>${bordered}<w:jc w:val="center"/>` +
        '<w:tblInd w:type="dxa" w:w="720"/></w:tblPr>' +
        grid(1000) +
        row(cell("", "a")) +
        "</w:tbl>"
    );
    expect(node.attrs.format).toEqual({
      borderTop: "0.5pt solid #000000",
      borderBottom: "0.5pt solid #000000",
      borderLeft: "0.5pt solid #000000",
      borderRight: "0.5pt solid #000000",
      align: "center",
      indentLeftPt: 36,
    });
  });

  it("reads an indent of nothing, and one that pushes the table off the margin", () => {
    const indent = (twips: string) =>
      requireTable(
        "<w:tbl>" +
          `<w:tblPr><w:tblInd w:type="dxa" w:w="${twips}"/></w:tblPr>` +
          grid(1000) +
          row(cell("", "a")) +
          "</w:tbl>"
      ).attrs.format;
    // Standing at the margin is something the table said, not something it left unsaid
    expect(indent("0")).toEqual({ indentLeftPt: 0 });
    expect(indent("-108")).toEqual({ indentLeftPt: -5.4 });
    expect(
      requireTable("<w:tbl>" + grid(1000) + row(cell("", "a")) + "</w:tbl>")
        .attrs.format
    ).toBeNull();
  });

  it("draws the default thickness for a line that names no thickness of its own", () => {
    const node = requireTable(
      "<w:tbl>" +
        '<w:tblPr><w:tblBorders><w:top w:val="single" w:color="FF0000"/>' +
        '<w:bottom w:val="single" w:sz="0"/></w:tblBorders></w:tblPr>' +
        grid(1000) +
        row(cell("", "a")) +
        "</w:tbl>"
    );
    // Switching such a line off would take away a line the style laid down
    expect(node.attrs.format).toEqual({
      borderTop: "0.5pt solid #FF0000",
      borderBottom: "0.5pt solid #000000",
    });
  });

  it("tells a shading that fills with nothing from one that says nothing at all", () => {
    const shading = (tblPr: string) =>
      styledTable(
        "<w:tbl>" +
          `<w:tblPr><w:tblStyle w:val="Filled"/>${tblPr}</w:tblPr>` +
          grid(1000) +
          row(cell('<w:shd w:val="clear" w:fill="auto"/>', "a")) +
          "</w:tbl>",
        '<w:style w:type="table" w:styleId="Filled">' +
          '<w:tblPr><w:shd w:val="clear" w:fill="FFFF00"/></w:tblPr></w:style>'
      );
    // The table takes the style's fill off again, which is how Word draws it
    expect(
      shading('<w:shd w:val="clear" w:fill="auto"/>').attrs.format
    ).toEqual({ background: "none" });
    // Saying nothing about a fill leaves the style's fill standing
    expect(shading("").attrs.format).toEqual({ background: "#FFFF00" });
    // A cell reads it the same way
    expect(shading("").child(0).child(0).attrs.format).toEqual({
      background: "none",
    });
  });

  /** A 2x2 table with these tcBorders on its top left cell */
  const quartered = (tcBorders = "") =>
    requireTable(
      "<w:tbl>" +
        `<w:tblPr>${bordered}</w:tblPr>` +
        grid(1000, 1000) +
        row(cell(tcBorders, "a"), cell("", "b")) +
        row(cell("", "c"), cell("", "d")) +
        "</w:tbl>"
    );

  it("a cell draws the table's lines, the outer one where it touches the edge of the grid", () => {
    const node = quartered();
    // The top left cell: the table's border above and to its left, its inside lines facing the rest
    expect(node.child(0).child(0).attrs.format).toEqual({
      borderTop: "0.5pt solid #000000",
      borderBottom: "1pt solid #FF0000",
      borderLeft: "0.5pt solid #000000",
      borderRight: "1pt solid #00FF00",
    });
    expect(node.child(1).child(1).attrs.format).toEqual({
      borderTop: "1pt solid #FF0000",
      borderBottom: "0.5pt solid #000000",
      borderLeft: "1pt solid #00FF00",
      borderRight: "0.5pt solid #000000",
    });
  });

  it("a border the cell wrote down beats the lines the table lays down", () => {
    const node = quartered(
      "<w:tcBorders>" +
        '<w:top w:val="nil"/>' +
        '<w:right w:val="double" w:sz="12" w:color="0000FF"/>' +
        "</w:tcBorders>"
    );
    expect(node.child(0).child(0).attrs.format).toMatchObject({
      // The cell switched off the border around the table
      borderTop: "none",
      borderRight: "1.5pt double #0000FF",
      borderBottom: "1pt solid #FF0000",
    });
  });

  it("a table with lines between its cells only draws nothing around the outside", () => {
    const node = requireTable(
      "<w:tbl>" +
        "<w:tblPr><w:tblBorders>" +
        '<w:insideH w:val="single" w:sz="8" w:color="FF0000"/>' +
        '<w:insideV w:val="single" w:sz="8" w:color="00FF00"/>' +
        "</w:tblBorders></w:tblPr>" +
        grid(1000, 1000) +
        row(cell("", "a"), cell("", "b")) +
        row(cell("", "c"), cell("", "d")) +
        "</w:tbl>"
    );
    expect(node.child(0).child(0).attrs.format).toEqual({
      borderBottom: "1pt solid #FF0000",
      borderRight: "1pt solid #00FF00",
    });
  });

  it("a merged cell counts the edge it reaches through the merge", () => {
    const node = requireTable(
      "<w:tbl>" +
        `<w:tblPr>${bordered}</w:tblPr>` +
        grid(1000, 1000) +
        row(cell('<w:vMerge w:val="restart"/>', "a"), cell("", "b")) +
        row(cell("<w:vMerge/>"), cell('<w:gridSpan w:val="1"/>', "d")) +
        "</w:tbl>"
    );
    // The rowspan carries the cell down to the last row, so it draws the table's bottom border
    expect(node.child(0).child(0).attrs.format).toEqual({
      borderTop: "0.5pt solid #000000",
      borderBottom: "0.5pt solid #000000",
      borderLeft: "0.5pt solid #000000",
      borderRight: "1pt solid #00FF00",
    });
  });

  /** The four sides of the top left cell of a 2x2 table whose first cell carries these tcBorders */
  const cellBorders = (sides: string) =>
    quartered(`<w:tcBorders>${sides}</w:tcBorders>`).child(0).child(0).attrs
      .format;

  it("rounds a line style CSS has no name for to the nearest kind it does", () => {
    expect(
      cellBorders(
        '<w:top w:val="triple" w:sz="12" w:color="0000FF"/>' +
          '<w:bottom w:val="dotDotDash" w:sz="8" w:color="0000FF"/>' +
          '<w:left w:val="threeDEmboss" w:sz="8" w:color="0000FF"/>' +
          '<w:right w:val="dashSmallGap" w:sz="8" w:color="0000FF"/>'
      )
    ).toMatchObject({
      borderTop: "1.5pt double #0000FF",
      borderBottom: "1pt dashed #0000FF",
      borderLeft: "1pt solid #0000FF",
      borderRight: "1pt dashed #0000FF",
    });
  });

  it("falls back to the lines the table lays down for a line style it does not know", () => {
    expect(
      cellBorders(
        '<w:top w:val="apples" w:sz="12" w:color="0000FF"/>' +
          '<w:bottom w:val="madeUpKind" w:sz="12" w:color="0000FF"/>'
      )
    ).toMatchObject({
      borderTop: "0.5pt solid #000000",
      borderBottom: "1pt solid #FF0000",
    });
  });

  it("reads the cell's shading, vertical alignment and padding", () => {
    const node = requireTable(
      "<w:tbl>" +
        grid(1000) +
        row(
          cell(
            '<w:shd w:val="clear" w:fill="bfbfbf"/><w:vAlign w:val="center"/>' +
              "<w:tcMar>" +
              '<w:top w:type="dxa" w:w="60"/><w:left w:type="dxa" w:w="100"/>' +
              '<w:bottom w:type="dxa" w:w="60"/><w:right w:type="dxa" w:w="100"/>' +
              "</w:tcMar>",
            "a"
          )
        ) +
        "</w:tbl>"
    );
    expect(node.child(0).child(0).attrs.format).toEqual({
      background: "#bfbfbf",
      verticalAlign: "center",
      paddingTopPt: 3,
      paddingRightPt: 5,
      paddingBottomPt: 3,
      paddingLeftPt: 5,
    });
  });

  it("reads a row height telling a minimum apart from an exact one", () => {
    const height = (trPr: string) =>
      requireTable(
        "<w:tbl>" +
          grid(1000) +
          `<w:tr><w:trPr>${trPr}</w:trPr>${cell("", "a")}</w:tr>` +
          "</w:tbl>"
      ).child(0).attrs.format;
    expect(height('<w:trHeight w:val="540" w:hRule="atLeast"/>')).toEqual({
      height: { rule: "atLeast", pt: 27 },
    });
    expect(height('<w:trHeight w:val="540" w:hRule="exact"/>')).toEqual({
      height: { rule: "exact", pt: 27 },
    });
    // With no hRule it is a minimum height
    expect(height('<w:trHeight w:val="540"/>')).toEqual({
      height: { rule: "atLeast", pt: 27 },
    });
    expect(
      height('<w:cantSplit w:val="0"/><w:tblHeader w:val="off"/>')
    ).toEqual({});
  });

  it("reads rows that repeat as headers or cannot split", () => {
    const format = (trPr: string) =>
      requireTable(
        "<w:tbl>" +
          grid(1000) +
          `<w:tr><w:trPr>${trPr}</w:trPr>${cell("", "a")}</w:tr>` +
          "</w:tbl>"
      ).child(0).attrs.format;

    expect(format("<w:tblHeader/><w:cantSplit/>")).toEqual({
      repeatHeader: true,
      cantSplit: true,
    });
    expect(
      format('<w:tblHeader w:val="true"/><w:cantSplit w:val="1"/>')
    ).toEqual({ repeatHeader: true, cantSplit: true });
  });

  it("holds on to the original formatting XML as it is", () => {
    const node = requireTable(
      "<w:tbl>" +
        '<w:tblPr><w:tblStyle w:val="Table1"/></w:tblPr>' +
        grid(1000) +
        `<w:tr><w:trPr><w:cantSplit w:val="0"/></w:trPr>` +
        cell('<w:vAlign w:val="center"/>', "a") +
        "</w:tr></w:tbl>"
    );
    expect(node.attrs.tblPr).toBe(
      '<w:tblPr><w:tblStyle w:val="Table1"/></w:tblPr>'
    );
    expect(node.child(0).attrs.trPr).toBe(
      '<w:trPr><w:cantSplit w:val="0"/></w:trPr>'
    );
    expect(node.child(0).child(0).attrs.tcPr).toBe(
      '<w:tcPr><w:vAlign w:val="center"/></w:tcPr>'
    );
  });
});

describe("a table whose lines come from a table style", () => {
  const side = (name: string, eighths: number) =>
    `<w:${name} w:val="single" w:sz="${eighths}" w:space="0" w:color="auto"/>`;

  /** Word's Table Grid: a 0.5pt line on all six sides, based on the default table style */
  const TABLE_GRID =
    '<w:style w:type="table" w:default="1" w:styleId="TableNormal">' +
    '<w:tblPr><w:tblCellMar><w:left w:type="dxa" w:w="108"/></w:tblCellMar>' +
    "</w:tblPr></w:style>" +
    '<w:style w:type="table" w:styleId="TableGrid"><w:basedOn w:val="TableNormal"/>' +
    "<w:tblPr><w:tblBorders>" +
    ["top", "left", "bottom", "right", "insideH", "insideV"]
      .map((name) => side(name, 4))
      .join("") +
    "</w:tblBorders></w:tblPr></w:style>";

  const GRID_LINE = "0.5pt solid #000000";

  /** The padding the cell margin of the default style above gives every cell: 108 twips */
  const GRID_PADDING = { paddingLeftPt: 5.4 };

  /** A 2x2 table that writes down nothing but the style it points at */
  const referencing = (tblStyle: string) =>
    "<w:tbl>" +
    `<w:tblPr><w:tblStyle w:val="${tblStyle}"/>` +
    '<w:tblW w:type="auto" w:w="0"/></w:tblPr>' +
    grid(1000, 1000) +
    row(cell("", "a"), cell("", "b")) +
    row(cell("", "c"), cell("", "d")) +
    "</w:tbl>";

  it("draws the grid the style defines, in the cells and around the table", () => {
    const node = styledTable(referencing("TableGrid"), TABLE_GRID);
    expect(node.child(0).child(0).attrs.format).toEqual({
      borderTop: GRID_LINE,
      borderBottom: GRID_LINE,
      borderLeft: GRID_LINE,
      borderRight: GRID_LINE,
      ...GRID_PADDING,
    });
    expect(node.attrs.format).toEqual({
      borderTop: GRID_LINE,
      borderBottom: GRID_LINE,
      borderLeft: GRID_LINE,
      borderRight: GRID_LINE,
    });
    // The inside lines are carried along, so an edit can derive the cell values again
    expect(node.attrs.styleInside).toEqual({
      horizontal: GRID_LINE,
      vertical: GRID_LINE,
    });
    // The cell margins are carried along for the same reason
    expect(node.attrs.styleCellMargins).toEqual({
      topPt: null,
      rightPt: null,
      bottomPt: null,
      leftPt: 5.4,
    });
  });

  it("the original formatting XML is left exactly as it was", () => {
    const node = styledTable(referencing("TableGrid"), TABLE_GRID);
    expect(node.attrs.tblPr).toBe(
      '<w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:type="auto" w:w="0"/></w:tblPr>'
    );
    expect(node.child(0).child(0).attrs.tcPr).toBeNull();
  });

  it("what the table wrote down itself beats the style", () => {
    const node = styledTable(
      "<w:tbl>" +
        '<w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblBorders>' +
        '<w:top w:val="single" w:sz="24" w:color="FF0000"/>' +
        '<w:insideH w:val="none"/>' +
        "</w:tblBorders></w:tblPr>" +
        grid(1000) +
        row(cell("", "a")) +
        row(cell("", "b")) +
        "</w:tbl>",
      TABLE_GRID
    );
    expect(node.attrs.format).toMatchObject({
      borderTop: "3pt solid #FF0000",
      // A side the table says nothing about still comes from the style
      borderBottom: GRID_LINE,
    });
    expect(node.child(0).child(0).attrs.format).toMatchObject({
      borderTop: "3pt solid #FF0000",
      // The line between the rows is the one the table switched off
      borderBottom: "none",
      borderLeft: GRID_LINE,
    });
  });

  it("falls back on the default table style when the style it points at is not there", () => {
    const node = styledTable(
      referencing("Missing"),
      '<w:style w:type="table" w:default="1" w:styleId="TableNormal">' +
        '<w:tblPr><w:tblBorders><w:insideH w:val="single" w:sz="4" w:color="999999"/>' +
        "</w:tblBorders></w:tblPr></w:style>",
      "TableNormal"
    );
    expect(node.attrs.styleInside).toEqual({
      horizontal: "0.5pt solid #999999",
      vertical: null,
    });
    // The style draws between the rows and nowhere else, so nothing is drawn around the table
    expect(node.child(0).child(0).attrs.format).toEqual({
      borderBottom: "0.5pt solid #999999",
    });
    expect(node.child(1).child(0).attrs.format).toEqual({
      borderTop: "0.5pt solid #999999",
    });
  });

  it("a table pointing at no style at all takes the default style too", () => {
    const node = styledTable(
      "<w:tbl>" + grid(1000) + row(cell("", "a")) + "</w:tbl>",
      TABLE_GRID,
      "TableGrid"
    );
    expect(node.attrs.styleInside).toEqual({
      horizontal: GRID_LINE,
      vertical: GRID_LINE,
    });
  });

  it("with no styles to look in, only what the table wrote down is drawn", () => {
    const node = requireTable(referencing("TableGrid"));
    // The table has a tblPr, so there is an empty display value, but not a single line in it
    expect(node.attrs.format).toEqual({});
    expect(node.attrs.styleInside).toBeNull();
    expect(node.child(0).child(0).attrs.format).toBeNull();
  });
});

describe("the parts of a table its style dresses on their own", () => {
  const side = (name: string, eighths: number, color = "000000") =>
    `<w:${name} w:val="single" w:sz="${eighths}" w:space="0" w:color="${color}"/>`;

  const shd = (fill: string) =>
    `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`;

  /**
   * A style after Word's List Table 3: a line above and below the header row, a line under every
   * banded row, a shaded header row in bold, and no lines anywhere else.
   */
  const LIST_TABLE =
    '<w:style w:type="table" w:default="1" w:styleId="TableNormal">' +
    "<w:tblPr/></w:style>" +
    '<w:style w:type="table" w:styleId="ListTable"><w:basedOn w:val="TableNormal"/>' +
    "<w:tblPr/>" +
    '<w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr><w:tcPr>' +
    shd("D9E2F3") +
    `<w:tcBorders>${side("top", 8)}${side("bottom", 8)}<w:insideV w:val="nil"/></w:tcBorders>` +
    "</w:tcPr></w:tblStylePr>" +
    '<w:tblStylePr w:type="band1Horz"><w:tcPr>' +
    `<w:tcBorders>${side("bottom", 4, "999999")}</w:tcBorders>` +
    "</w:tcPr></w:tblStylePr>" +
    '<w:tblStylePr w:type="firstCol"><w:rPr><w:b/></w:rPr></w:tblStylePr>' +
    '<w:tblStylePr w:type="neCell"><w:tcPr>' +
    shd("000000") +
    "</w:tcPr></w:tblStylePr>" +
    "</w:style>";

  const HEADER_FILL = "#D9E2F3";
  const HEADER_LINE = "1pt solid #000000";
  const BAND_LINE = "0.5pt solid #999999";

  /** A 2-column table of `rows` rows whose tblLook is written out of these attributes */
  const looking = (look: string, rows: number) =>
    "<w:tbl>" +
    '<w:tblPr><w:tblStyle w:val="ListTable"/>' +
    `<w:tblLook ${look}/></w:tblPr>` +
    grid(1000, 1000) +
    Array.from({ length: rows }, (_, index) =>
      row(cell("", `a${index}`), cell("", `b${index}`))
    ).join("") +
    "</w:tbl>";

  const formatAt = (node: PMNode, rowIndex: number, col: number) =>
    node.child(rowIndex).child(col).attrs.format;

  it("draws the shading and the lines the header row takes from its style", () => {
    const node = styledTable(
      looking('w:firstRow="1" w:noHBand="1"', 3),
      LIST_TABLE
    );
    expect(formatAt(node, 0, 0)).toMatchObject({
      background: HEADER_FILL,
      borderTop: HEADER_LINE,
      borderBottom: HEADER_LINE,
      // The header row is one row deep, so the line between its cells is the one it wrote as nil
      borderRight: "none",
    });
    // The row under it belongs to no part the style dresses
    expect(formatAt(node, 1, 0)).toBeNull();
  });

  it("bands the rows the header row is not part of", () => {
    const node = styledTable(looking('w:firstRow="1"', 4), LIST_TABLE);
    // The header row is dressed as the header and banded with nothing
    expect(formatAt(node, 0, 0)).toMatchObject({ background: HEADER_FILL });
    expect(formatAt(node, 1, 0)).toEqual({ borderBottom: BAND_LINE });
    expect(formatAt(node, 2, 0)).toBeNull();
    expect(formatAt(node, 3, 0)).toEqual({ borderBottom: BAND_LINE });
  });

  it("dresses no part the table did not take, and bands it where it said nothing", () => {
    const node = styledTable(looking('w:firstRow="0"', 3), LIST_TABLE);
    // The first row is banded like any other, and takes none of the header formatting
    expect(formatAt(node, 0, 0)).toEqual({ borderBottom: BAND_LINE });
    expect(formatAt(node, 1, 0)).toBeNull();
  });

  it("reads a table taking its parts through the legacy bitmask the same way", () => {
    // 0x04A0: the header row and the first column, with no column banding
    const node = styledTable(looking('w:val="04A0"', 3), LIST_TABLE);
    expect(formatAt(node, 0, 0)).toMatchObject({ background: HEADER_FILL });
    expect(formatAt(node, 1, 0)).toEqual({ borderBottom: BAND_LINE });
  });

  it("takes nothing at all from a style that dresses no part of a table", () => {
    const node = styledTable(
      looking('w:firstRow="1"', 3),
      '<w:style w:type="table" w:styleId="ListTable"><w:tblPr/></w:style>'
    );
    expect(formatAt(node, 0, 0)).toBeNull();
    expect(node.attrs.styleConditions).toBeNull();
  });

  it("carries what the style dresses each part with, so an edit can derive the cells again", () => {
    const node = styledTable(looking('w:firstRow="1"', 3), LIST_TABLE);
    const conditions = node.attrs.styleConditions;
    expect(Object.keys(conditions)).toEqual([
      "band1Horz",
      "firstRow",
      "firstCol",
      "neCell",
    ]);
    expect(conditions.firstRow).toMatchObject({
      background: HEADER_FILL,
      inside: { horizontal: null, vertical: "none" },
    });
    expect(node.attrs.styleBands).toBeNull();
  });

  /** The rows of this table whose cells draw the line the band lays down under it */
  const bandedRows = (node: PMNode): number[] =>
    node.children.flatMap((row, index) =>
      row.child(0).attrs.format?.borderBottom === BAND_LINE ? [index] : []
    );

  it("counts a band as as many rows as the style said", () => {
    const banded = (bandSize: string) =>
      styledTable(
        looking('w:firstRow="1"', 7),
        LIST_TABLE.replace(
          '<w:basedOn w:val="TableNormal"/><w:tblPr/>',
          '<w:basedOn w:val="TableNormal"/>' +
            `<w:tblPr><w:tblStyleRowBandSize w:val="${bandSize}"/></w:tblPr>`
        )
      );
    const two = banded("2");
    expect(two.attrs.styleBands).toEqual({ row: 2, col: null });
    // Rows 1 and 2 make up the first band and rows 5 and 6 the third, so the line the band draws
    // under itself falls under the second row of each
    expect(bandedRows(two)).toEqual([2, 6]);
    // With one row to a band it falls under every other row instead
    expect(bandedRows(banded("1"))).toEqual([1, 3, 5]);
  });

  it("what the cell wrote down itself still beats the part it belongs to", () => {
    const node = styledTable(
      "<w:tbl>" +
        '<w:tblPr><w:tblStyle w:val="ListTable"/>' +
        '<w:tblLook w:firstRow="1" w:noHBand="1"/></w:tblPr>' +
        grid(1000, 1000) +
        row(cell(shd("FFFF00"), "a"), cell("", "b")) +
        row(cell("", "c"), cell("", "d")) +
        "</w:tbl>",
      LIST_TABLE
    );
    expect(formatAt(node, 0, 0)).toMatchObject({
      background: "#FFFF00",
      borderTop: HEADER_LINE,
    });
  });

  it("dresses the text inside a cell with what the part it stands in gives it", () => {
    const node = styledTable(
      looking('w:firstRow="1" w:firstColumn="1" w:noHBand="1"', 3),
      LIST_TABLE
    );
    const paragraphOf = (rowIndex: number, col: number) =>
      node.child(rowIndex).child(col).child(0);

    // The header row and the first column are both dressed in bold
    expect(paragraphOf(0, 1).attrs.styleRun).toEqual({ bold: true });
    expect(paragraphOf(1, 0).attrs.styleRun).toEqual({ bold: true });
    // and the text inside them is drawn in it
    expect(paragraphOf(0, 1).child(0).marks[0].attrs.format).toEqual({
      bold: true,
    });
    // A cell belonging to neither wears nothing of the style
    expect(paragraphOf(1, 1).attrs.styleRun).toBeNull();
    expect(paragraphOf(1, 1).child(0).marks[0].attrs.format).toBeNull();
  });

  it("dresses the corner where a row and a column the table takes meet", () => {
    const node = styledTable(
      looking('w:firstRow="1" w:lastColumn="1" w:noHBand="1"', 3),
      LIST_TABLE
    );
    // The top right cell stands in the header row and in the last column, which is the NE corner
    expect(formatAt(node, 0, 1)).toMatchObject({ background: "#000000" });
    expect(formatAt(node, 0, 0)).toMatchObject({ background: HEADER_FILL });
  });
});

describe("the cell margins a table lays down", () => {
  /** One side of a cell margin, in twips */
  const margin = (name: string, twips: number) =>
    `<w:${name} w:w="${twips}" w:type="dxa"/>`;

  const cellMar = (...sides: string[]) =>
    `<w:tblCellMar>${sides.join("")}</w:tblCellMar>`;

  /** The margins almost every table carries: none above or below, 108 twips at the sides */
  const WORD_MARGINS = cellMar(
    margin("top", 0),
    margin("left", 108),
    margin("bottom", 0),
    margin("right", 108)
  );

  /** The padding those margins turn into */
  const WORD_PADDING = {
    paddingTopPt: 0,
    paddingRightPt: 5.4,
    paddingBottomPt: 0,
    paddingLeftPt: 5.4,
  };

  /** A single-row table whose tblPr writes down nothing but the given cell margins */
  const withMargins = (tblCellMar: string, ...cells: string[]) =>
    "<w:tbl>" +
    `<w:tblPr>${tblCellMar}</w:tblPr>` +
    grid(1000, 1000) +
    row(...cells) +
    "</w:tbl>";

  it("gives every cell the padding the tblPr writes", () => {
    const node = requireTable(
      withMargins(WORD_MARGINS, cell("", "a"), cell("", "b"))
    );
    expect(node.child(0).child(0).attrs.format).toEqual(WORD_PADDING);
    expect(node.child(0).child(1).attrs.format).toEqual(WORD_PADDING);
  });

  it("reads strict leading and trailing margins for left-to-right display", () => {
    const node = requireTable(
      withMargins(
        cellMar(margin("start", 120), margin("end", 180)),
        cell("", "a"),
        cell("", "b")
      )
    );
    expect(node.child(0).child(0).attrs.format).toEqual({
      paddingLeftPt: 6,
      paddingRightPt: 9,
    });
  });

  it("lets the cell's own tcMar win, one side at a time", () => {
    const node = requireTable(
      withMargins(
        WORD_MARGINS,
        cell(`<w:tcMar>${margin("left", 400)}</w:tcMar>`, "a"),
        cell("", "b")
      )
    );
    expect(node.child(0).child(0).attrs.format).toEqual({
      ...WORD_PADDING,
      // The one side the cell wrote itself, with the other three still the table's
      paddingLeftPt: 20,
    });
    expect(node.child(0).child(1).attrs.format).toEqual(WORD_PADDING);
  });

  it("sets no padding when neither the table nor the cell writes a margin", () => {
    const node = requireTable(
      "<w:tbl>" + grid(1000) + row(cell("", "a")) + "</w:tbl>"
    );
    // Nothing is written down, so the padding on screen is the stylesheet's
    expect(node.child(0).child(0).attrs.format).toBeNull();
  });

  it("reads a margin of nothing, and leaves a unit it cannot use to the level above", () => {
    const node = styledTable(
      withMargins(
        cellMar(
          '<w:top w:w="500" w:type="nil"/>',
          '<w:left w:w="50" w:type="pct"/>'
        ),
        cell("", "a"),
        cell("", "b")
      ),
      '<w:style w:type="table" w:default="1" w:styleId="TableNormal">' +
        `<w:tblPr>${WORD_MARGINS}</w:tblPr></w:style>`,
      "TableNormal"
    );
    expect(node.child(0).child(0).attrs.format).toEqual({
      ...WORD_PADDING,
      // `nil` is a margin of nothing whatever number stands beside it
      paddingTopPt: 0,
      // A share of the page is a unit we cannot turn into points, so the style's margin stands
      paddingLeftPt: 5.4,
    });
  });

  it("layers the tblPr margins on top of the ones the table style laid down", () => {
    const node = styledTable(
      withMargins(cellMar(margin("left", 400)), cell("", "a"), cell("", "b")),
      '<w:style w:type="table" w:default="1" w:styleId="TableNormal">' +
        `<w:tblPr>${WORD_MARGINS}</w:tblPr></w:style>`,
      "TableNormal"
    );
    expect(node.child(0).child(0).attrs.format).toEqual({
      ...WORD_PADDING,
      paddingLeftPt: 20,
    });
  });
});

describe("the table styles of table-styles.docx", () => {
  const HEADER_FILL = "#D9E2F3";
  const BAND_FILL = "#F2F2F2";
  const CORNER_FILL = "#FFF2CC";
  const GRID_LINE = "0.5pt solid #7F7F7F";

  /** The three tables of the fixture, in the order the body holds them */
  function fixtureTables(): PMNode[] {
    const { doc } = importDocx(readFixture("table-styles.docx"));
    const tables: PMNode[] = [];
    doc.forEach((block) => {
      if (block.type.name === "table") tables.push(block);
    });
    return tables;
  }

  const formatAt = (table: PMNode, rowIndex: number, col: number) =>
    table.child(rowIndex).child(col).attrs.format;

  const runAt = (table: PMNode, rowIndex: number, col: number) =>
    table.child(rowIndex).child(col).child(0).attrs.styleRun;

  it("draws the header row, the closing row, the first column and the corner of the first table", () => {
    const [attributes] = fixtureTables();

    expect(formatAt(attributes, 0, 0)).toMatchObject({
      background: HEADER_FILL,
      borderBottom: "1.5pt solid #404040",
      // The header row writes its inside line as nil, so its cells stand as one band
      borderRight: "none",
    });
    expect(runAt(attributes, 0, 0)).toEqual({ bold: true, italic: true });
    // The top right cell is the corner the style dresses on its own
    expect(formatAt(attributes, 0, 2)).toMatchObject({
      background: CORNER_FILL,
    });
    // The closing row is drawn under a double line and in bold
    expect(formatAt(attributes, 3, 0)).toMatchObject({
      borderTop: "0.75pt double #404040",
    });
    expect(runAt(attributes, 3, 1)).toEqual({ bold: true });
    // The first column is drawn in italics, the rest of the row is not
    expect(runAt(attributes, 2, 0)).toEqual({ italic: true });
    expect(runAt(attributes, 2, 1)).toBeNull();
  });

  it("bands the rows the header row and the closing row are not part of", () => {
    const [attributes] = fixtureTables();
    expect(formatAt(attributes, 1, 1)).toMatchObject({
      background: BAND_FILL,
    });
    expect(formatAt(attributes, 2, 1)).toEqual({
      borderTop: GRID_LINE,
      borderBottom: GRID_LINE,
      borderLeft: GRID_LINE,
      borderRight: GRID_LINE,
      paddingTopPt: 0,
      paddingRightPt: 5.4,
      paddingBottomPt: 0,
      paddingLeftPt: 5.4,
    });
  });

  it("reads the table naming its parts through the legacy bitmask the same way", () => {
    const [, legacy] = fixtureTables();
    expect(formatAt(legacy, 0, 0)).toMatchObject({ background: HEADER_FILL });
    expect(formatAt(legacy, 1, 0)).toMatchObject({ background: BAND_FILL });
    expect(runAt(legacy, 1, 0)).toEqual({ italic: true });
    // 0x04A0 takes the first row and the first column but not the last column, so there is no
    // corner where a row and a column the table takes meet
    expect(formatAt(legacy, 0, 2)).toMatchObject({ background: HEADER_FILL });
  });

  it("bands two rows at a time where the style says so", () => {
    const [, , wide] = fixtureTables();
    expect(wide.attrs.styleBands).toEqual({ row: 2, col: 1 });
    expect(formatAt(wide, 1, 0)).toMatchObject({ background: BAND_FILL });
    expect(formatAt(wide, 2, 0)).toMatchObject({ background: BAND_FILL });
    expect(formatAt(wide, 3, 0)?.background).toBeUndefined();
    expect(formatAt(wide, 4, 0)?.background).toBeUndefined();
  });

  it("carries the conditional formatting the cell recorded along untouched", () => {
    const [attributes] = fixtureTables();
    // What part of the table a cell belongs to is worked out from where it sits; the record the
    // document wrote is preserved rather than read
    expect(attributes.child(0).child(0).attrs.tcPr).toBe(
      '<w:tcPr><w:cnfStyle w:val="101000000100"/>' +
        '<w:tcW w:w="2400" w:type="dxa"/></w:tcPr>'
    );
  });
});

describe("a cell paragraph carrying markup the editor does not model", () => {
  it("stays an editable paragraph, keeping the element inside its run", () => {
    const node = requireTable(
      "<w:tbl>" +
        grid(1000) +
        "<w:tr><w:tc><w:p><w:r><w:lastRenderedPageBreak/>" +
        "<w:t>a</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
    );
    const block = node.child(0).child(0).child(0);

    expect(block.type.name).toBe("paragraph");
    expect(block.textContent).toBe("a");
    expect(block.child(0).type.name).toBe("rawRunContent");
  });
});

/**
 * How many tables each fixture deliberately keeps whole, which is only ever a structure a reader
 * could not take apart. Named per file rather than counted across the corpus, so a table sliding
 * into the demoting default fails here.
 *
 * `content-controls.docx` carries one: a control holding two `w:tr`, where a row wrapper can only
 * be carried by the single row it stands around (§17.5.2.35).
 */
const DEMOTED_TABLES: Readonly<Record<string, number>> = {
  "content-controls.docx": 1,
};

describe("tables in the fixtures", () => {
  it.each(fixtureNames)(
    "%s: a table is kept whole only where the fixture says so",
    (name) => {
      const { doc } = importDocx(readFixture(name));
      let tables = 0;
      let demoted = 0;
      doc.forEach((block) => {
        if (block.attrs.name === "w:tbl") demoted += 1;
        if (block.type.name === "table") tables += 1;
      });
      expect(demoted).toBe(DEMOTED_TABLES[name] ?? 0);
      expect(tables).toBeGreaterThan(0);
    }
  );

  it.each(fixtureNames)(
    "%s: prosemirror-tables finds nothing to repair",
    (name) => {
      const { doc } = importDocx(readFixture(name));
      const state = EditorState.create({ doc, schema: docxSchema });
      expect(fixTables(state)).toBeUndefined();
    }
  );
});
