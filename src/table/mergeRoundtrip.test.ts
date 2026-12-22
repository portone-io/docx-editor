// @vitest-environment jsdom
/**
 * Every rectangle of a small table that can be merged, merged in the editor's own state, written
 * out and opened again, then split and written out once more.
 *
 * A table whose rows and grid disagree opens again as a preserved block nobody can edit, so what
 * is compared is the whole grid rather than the merged cell alone.
 */

import type { Node as PMNode } from "prosemirror-model";
import type { EditorState } from "prosemirror-state";
import { CellSelection, TableMap } from "prosemirror-tables";
import { describe, expect, it } from "vitest";
import { makeDocx } from "../__testing__/docx";
import { runCommand } from "../__testing__/editing";
import { exportDocx } from "../docx/exportDocx";
import { importDocx } from "../docx/importDocx";
import type { SessionStore } from "../docx/session";
import { undo } from "../editor/commands";
import { editorStateForSession } from "../editor/createEditor";
import { mergeCells, splitCell } from "./commands";
import { canMergeCells } from "./merge";

interface CellShape {
  span?: number;
  merge?: "restart" | "continue";
}

const cellXml = (text: string, { span, merge }: CellShape = {}) =>
  "<w:tc><w:tcPr>" +
  (span ? `<w:gridSpan w:val="${span}"/>` : "") +
  (merge ? `<w:vMerge w:val="${merge}"/>` : "") +
  "</w:tcPr>" +
  (merge === "continue"
    ? "<w:p/></w:tc>"
    : `<w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`);

const rowXml = (cells: string, trPr = "") => `<w:tr>${trPr}${cells}</w:tr>`;

const tableXml = (columns: number, ...rows: string[]) =>
  `<w:tbl><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(columns)}</w:tblGrid>` +
  `${rows.join("")}</w:tbl><w:p/>`;

const DOWN: CellShape = { merge: "restart" };
const ON: CellShape = { merge: "continue" };

const plain = (columns: number, rows: number) =>
  tableXml(
    columns,
    ...Array.from({ length: rows }, (_row, row) =>
      rowXml(
        Array.from({ length: columns }, (_column, column) =>
          cellXml(`${row}${column}`)
        ).join("")
      )
    )
  );

const TABLES: Readonly<Record<string, string>> = {
  "one column": plain(1, 3),
  "two columns": plain(2, 3),
  "three columns": plain(3, 3),
  "a column merged over the first two rows": tableXml(
    3,
    rowXml(cellXml("tall", DOWN) + cellXml("01") + cellXml("02")),
    rowXml(cellXml("", ON) + cellXml("11") + cellXml("12")),
    rowXml(cellXml("20") + cellXml("21") + cellXml("22"))
  ),
  "a middle column merged over the whole height": tableXml(
    3,
    rowXml(cellXml("00") + cellXml("tall", DOWN) + cellXml("02")),
    rowXml(cellXml("10") + cellXml("", ON) + cellXml("12")),
    rowXml(cellXml("20") + cellXml("", ON) + cellXml("22"))
  ),
  "a wide row between two plain ones": tableXml(
    3,
    rowXml(cellXml("00") + cellXml("01") + cellXml("02")),
    rowXml(cellXml("wide", { span: 3 })),
    rowXml(cellXml("20") + cellXml("21") + cellXml("22"))
  ),
  "merges that step past each other": tableXml(
    3,
    rowXml(cellXml("left", DOWN) + cellXml("01") + cellXml("02")),
    rowXml(cellXml("", ON) + cellXml("11") + cellXml("right", DOWN)),
    rowXml(cellXml("20") + cellXml("21") + cellXml("", ON))
  ),
  "a block two rows high and two columns wide": tableXml(
    3,
    rowXml(cellXml("block", { span: 2, ...DOWN }) + cellXml("02")),
    rowXml(cellXml("", { span: 2, ...ON }) + cellXml("12")),
    rowXml(cellXml("20") + cellXml("21") + cellXml("22"))
  ),
};

function firstTable(doc: PMNode): PMNode {
  const table = doc.child(0);
  // The name says more than a failing cast would: a table that lost its grid is a `rawBlock`
  expect(table.type.name).toBe("table");
  return table;
}

/** Every cell of the table: its text and its merges, row by row, with the grid it stands on */
function shapeOf(table: PMNode) {
  const map = TableMap.get(table);
  return {
    width: map.width,
    problems: map.problems,
    rows: table.children.map((row) =>
      row.children.map(
        ({ textContent, attrs: { colspan, rowspan } }) =>
          `${textContent} ${colspan}x${rowspan}`
      )
    ),
  };
}

function reopened(state: EditorState, session: SessionStore): PMNode {
  return firstTable(importDocx(exportDocx(state.doc, session)).doc);
}

function selectCells(
  state: EditorState,
  anchor: number,
  head: number
): EditorState {
  return state.apply(
    state.tr.setSelection(CellSelection.create(state.doc, anchor, head))
  );
}

/** Every selection of the table that can be merged, one for each rectangle */
function mergeable(state: EditorState): EditorState[] {
  const cells: number[] = [];
  state.doc.descendants((node, pos) => {
    if (node.type.spec.tableRole === "cell") cells.push(pos);
    return true;
  });
  const map = TableMap.get(firstTable(state.doc));
  const seen = new Set<string>();
  return cells
    .flatMap((anchor) => cells.map((head) => ({ anchor, head })))
    .filter(({ anchor, head }) => {
      const { top, left, bottom, right } = map.rectBetween(
        anchor - 1,
        head - 1
      );
      const key = [top, left, bottom, right].join();
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    })
    .map(({ anchor, head }) => selectCells(state, anchor, head))
    .filter(canMergeCells);
}

describe.each(Object.entries(TABLES))("merging in a table of %s", (_, body) => {
  const { doc, session } = importDocx(makeDocx(body));
  const opened = editorStateForSession({ doc, session });
  const { width } = TableMap.get(firstTable(opened.doc));

  it("leaves a table that opens again as the same table, and splits into one", () => {
    const selections = mergeable(opened);
    expect(selections.length).toBeGreaterThan(0);

    for (const selected of selections) {
      const merged = runCommand(selected, mergeCells);
      const shape = shapeOf(firstTable(merged.doc));
      expect(shape).toMatchObject({ width, problems: null });
      expect([...merged.doc.textContent].sort()).toEqual(
        [...opened.doc.textContent].sort()
      );
      expect(shapeOf(reopened(merged, session))).toEqual(shape);

      expect(runCommand(merged, undo).doc.eq(opened.doc)).toBe(true);

      // One column merged down to one row is a plain cell, with nothing to split
      if (!splitCell(merged)) continue;
      const split = runCommand(merged, splitCell);
      const splitShape = shapeOf(firstTable(split.doc));
      expect(splitShape).toMatchObject({ width, problems: null });
      expect(shapeOf(reopened(split, session))).toEqual(splitShape);
    }
  });
});

/** The state with the block between the cells reading these selected */
function selectedBetween(
  opened: EditorState,
  from: string,
  to: string
): EditorState {
  const at = new Map<string, number>();
  opened.doc.descendants((node, pos) => {
    if (node.type.spec.tableRole !== "cell") return true;
    at.set(node.textContent, pos);
    return false;
  });
  const anchor = at.get(from);
  const head = at.get(to);
  if (anchor === undefined || head === undefined) {
    throw new Error(`cells not found: ${from}, ${to}`);
  }
  return selectCells(opened, anchor, head);
}

const openedTable = (body: string) =>
  editorStateForSession(importDocx(makeDocx(body)));

describe("the rows a merge leaves with no cell of their own", () => {
  const rowsAfter = (body: string, from: string, to: string) =>
    shapeOf(
      firstTable(
        runCommand(selectedBetween(openedTable(body), from, to), mergeCells).doc
      )
    ).rows;

  it("go with it when whole rows are merged", () => {
    expect(rowsAfter(plain(2, 3), "00", "11")).toEqual([
      ["00011011 2x1"],
      ["20 1x1", "21 1x1"],
    ]);
  });

  it("leave one row of one cell when the whole table is merged", () => {
    expect(rowsAfter(plain(2, 3), "00", "21")).toEqual([["000110112021 2x1"]]);
  });

  it("stay when whole columns are merged beside others", () => {
    expect(rowsAfter(plain(3, 2), "00", "11")).toEqual([
      ["00011011 2x2", "02 1x1"],
      ["12 1x1"],
    ]);
  });

  it("go, and shorten the cell reaching down beside them, where that cell covers the rest", () => {
    const body = tableXml(
      3,
      rowXml(cellXml("tall", DOWN) + cellXml("01") + cellXml("02")),
      rowXml(cellXml("", ON) + cellXml("11") + cellXml("12")),
      rowXml(cellXml("", ON) + cellXml("21") + cellXml("22"))
    );
    expect(rowsAfter(body, "01", "12")).toEqual([
      ["tall 1x2", "01021112 2x1"],
      ["21 1x1", "22 1x1"],
    ]);
  });

  it("leave the merged cell selected", () => {
    const merged = runCommand(
      selectedBetween(openedTable(plain(2, 3)), "00", "11"),
      mergeCells
    );
    const { selection } = merged;
    if (!(selection instanceof CellSelection)) throw new Error("no cells");
    expect(selection.$anchorCell.nodeAfter?.textContent).toBe("00011011");
    expect(selection.$headCell.pos).toBe(selection.$anchorCell.pos);
  });
});

const height = (twips: number, rule: "exact" | "atLeast" = "atLeast") =>
  `<w:trHeight w:val="${twips}" w:hRule="${rule}"/>`;

/** The attrs each row of the table is left with */
const rowAttrsAfter = (body: string, from: string, to: string) =>
  firstTable(
    runCommand(selectedBetween(openedTable(body), from, to), mergeCells).doc
  ).children.map((row) => row.attrs);

describe("the height of rows merged into one", () => {
  const heightAfter = (...heights: string[]) => {
    const names = ["a", "b", "c"].slice(0, heights.length);
    const body = tableXml(
      2,
      ...names.map((name, index) =>
        rowXml(
          cellXml(name) + cellXml(`${name}'`),
          `<w:trPr><w:cantSplit/>${heights[index]}</w:trPr>`
        )
      )
    );
    return rowAttrsAfter(body, "a", `${names[names.length - 1]}'`)[0];
  };

  it("is what they came to, which the text may grow past even where each was exact", () => {
    const exact = height(400, "exact");
    expect(heightAfter(exact, exact, exact)).toMatchObject({
      trPr: `<w:trPr><w:cantSplit/>${height(1200)}</w:trPr>`,
      format: { height: { rule: "atLeast", pt: 60 }, cantSplit: true },
    });
  });

  it.each([
    ["one that grew with its text", [height(400, "exact"), height(600)], 50],
    ["one below that stated no height", [height(400, "exact"), ""], 20],
    ["one above that stated no height", ["", height(400, "exact")], 20],
  ])("may grow once an exact row is merged with %s", (_which, heights, pt) => {
    expect(heightAfter(...heights).format).toMatchObject({
      height: { rule: "atLeast", pt },
    });
  });

  it("stays unstated where no row stated one", () => {
    expect(heightAfter("", "").trPr).toBe("<w:trPr><w:cantSplit/></w:trPr>");
  });

  it("is written onto a row that keeps its content control", () => {
    const sized = (text: string) =>
      rowXml(
        cellXml(text) + cellXml(`${text}'`),
        `<w:trPr>${height(400)}</w:trPr>`
      );
    const wrapped =
      '<w:sdt><w:sdtPr><w:id w:val="4"/><w:lock w:val="sdtLocked"/></w:sdtPr>' +
      `<w:sdtContent>${sized("a")}</w:sdtContent></w:sdt>`;
    const [joined] = rowAttrsAfter(tableXml(2, wrapped, sized("b")), "a", "b'");
    expect(joined).toMatchObject({
      sdtPrefix: expect.stringContaining('<w:id w:val="4"/>'),
      sdtDeletionLocked: true,
      format: { height: { rule: "atLeast", pt: 40 } },
    });
  });

  it("goes to the row right above, where a row between two that go stays", () => {
    const sized = (twips: number, cells: string) =>
      rowXml(cells, `<w:trPr>${height(twips)}</w:trPr>`);
    const body = tableXml(
      2,
      sized(200, cellXml("upper", DOWN) + cellXml("0")),
      sized(400, cellXml("", ON) + cellXml("1")),
      sized(600, cellXml("lower", DOWN) + cellXml("2")),
      sized(800, cellXml("", ON) + cellXml("3"))
    );
    expect(rowAttrsAfter(body, "0", "3").map(({ format }) => format)).toEqual([
      { height: { rule: "atLeast", pt: 30 } },
      { height: { rule: "atLeast", pt: 70 } },
    ]);
  });
});

describe("header rows merged into one", () => {
  const header = (text: string) =>
    rowXml(
      cellXml(text) + cellXml(`${text}'`),
      `<w:trPr><w:cantSplit/><w:tblHeader/></w:trPr>`
    );
  const bodyRow = rowXml(cellXml("body") + cellXml("body'"));

  it("stay a header row, which a page repeats", () => {
    const body = tableXml(2, header("a"), header("b"), bodyRow);
    expect(rowAttrsAfter(body, "a", "b'")[0]).toMatchObject({
      trPr: "<w:trPr><w:cantSplit/><w:tblHeader/></w:trPr>",
      format: { repeatHeader: true },
    });
  });

  it("are a body row once a body row went into them", () => {
    const body = tableXml(2, header("a"), header("b"), bodyRow);
    expect(rowAttrsAfter(body, "a", "body'")[0]).toMatchObject({
      trPr: "<w:trPr><w:cantSplit/></w:trPr>",
      format: { cantSplit: true },
    });
    expect(rowAttrsAfter(body, "a", "body'")[0].format).not.toHaveProperty(
      "repeatHeader"
    );
  });
});

describe("what keeps rows from being merged into one", () => {
  const MARKER = '<w:bookmarkStart w:id="1" w:name="here"/>';
  const END = '<w:bookmarkEnd w:id="1"/>';
  const first = rowXml(cellXml("00") + cellXml("01"));
  const second = rowXml(cellXml("10") + cellXml("11"));
  const third = rowXml(cellXml("20") + cellXml("21"));

  it("is a marker standing on a row that would go", () => {
    const body = tableXml(2, first, second + MARKER, third + END);
    expect(canMergeCells(selectedBetween(openedTable(body), "00", "11"))).toBe(
      false
    );
  });

  it("is a lock keeping such a row from being deleted", () => {
    const locked =
      '<w:sdt><w:sdtPr><w:id w:val="4"/><w:lock w:val="sdtLocked"/></w:sdtPr>' +
      `<w:sdtContent>${second}</w:sdtContent></w:sdt>`;
    expect(
      canMergeCells(
        selectedBetween(openedTable(tableXml(2, first, locked)), "00", "11")
      )
    ).toBe(false);
  });

  it("is a cell reaching down beside them out of a row with locked contents", () => {
    const body = tableXml(
      3,
      '<w:sdt><w:sdtPr><w:id w:val="4"/><w:lock w:val="contentLocked"/></w:sdtPr>' +
        `<w:sdtContent>${rowXml(cellXml("tall", DOWN) + cellXml("01") + cellXml("02"))}</w:sdtContent></w:sdt>`,
      rowXml(cellXml("", ON) + cellXml("11") + cellXml("12")),
      rowXml(cellXml("", ON) + cellXml("21") + cellXml("22"))
    );
    expect(canMergeCells(selectedBetween(openedTable(body), "11", "22"))).toBe(
      false
    );
  });

  it("is not a locked cell reaching down beside them, which keeps its lock", () => {
    const body = tableXml(
      2,
      rowXml(
        '<w:sdt><w:sdtPr><w:id w:val="4"/><w:lock w:val="sdtContentLocked"/></w:sdtPr>' +
          `<w:sdtContent>${cellXml("shut", DOWN)}</w:sdtContent></w:sdt>` +
          cellXml("01")
      ),
      rowXml(cellXml("", ON) + cellXml("11"))
    );
    const merged = runCommand(
      selectedBetween(openedTable(body), "01", "11"),
      mergeCells
    );
    const table = firstTable(merged.doc);
    expect(shapeOf(table).rows).toEqual([["shut 1x1", "0111 1x1"]]);
    expect(table.child(0).child(0).attrs).toMatchObject({
      sdtContentsLocked: true,
      sdtDeletionLocked: true,
    });
  });
});
