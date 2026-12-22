import type { Node as PMNode } from "prosemirror-model";
import type { EditorState } from "prosemirror-state";
import { CellSelection, TableMap } from "prosemirror-tables";
import { makeDocx } from "../../__testing__/docx";
import { exportDocx } from "../../docx/exportDocx";
import { importDocx } from "../../docx/importDocx";
import type { SessionStore } from "../../docx/session";
import { editorStateForSession } from "../../editor/createEditor";

interface CellShape {
  span?: number;
  merge?: "restart" | "continue";
}

export const cellXml = (text: string, { span, merge }: CellShape = {}) =>
  "<w:tc><w:tcPr>" +
  (span ? `<w:gridSpan w:val="${span}"/>` : "") +
  (merge ? `<w:vMerge w:val="${merge}"/>` : "") +
  "</w:tcPr>" +
  (merge === "continue"
    ? "<w:p/></w:tc>"
    : `<w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`);

export const rowXml = (cells: string, trPr = "") =>
  `<w:tr>${trPr}${cells}</w:tr>`;

export const tableXml = (columns: number, ...rows: string[]) =>
  `<w:tbl><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(columns)}</w:tblGrid>` +
  `${rows.join("")}</w:tbl><w:p/>`;

export const DOWN: CellShape = { merge: "restart" };
export const ON: CellShape = { merge: "continue" };

export const plain = (columns: number, rows: number) =>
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

export const TABLES: Readonly<Record<string, string>> = {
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

export function firstTable(doc: PMNode): PMNode {
  const table = doc.child(0);
  // A table whose grid could not be read is a `rawBlock`
  if (table.type.name !== "table")
    throw new Error(`opened as ${table.type.name}`);
  return table;
}

/** Every cell of the table: its text and its merges, row by row, with the grid it stands on */
export function shapeOf(table: PMNode) {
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

export function reopened(state: EditorState, session: SessionStore): PMNode {
  return firstTable(importDocx(exportDocx(state.doc, session)).doc);
}

export function selectCells(
  state: EditorState,
  anchor: number,
  head: number
): EditorState {
  return state.apply(
    state.tr.setSelection(CellSelection.create(state.doc, anchor, head))
  );
}

/** The state with the block between the cells reading these selected */
export function selectedBetween(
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

export const openedTable = (body: string) =>
  editorStateForSession(importDocx(makeDocx(body)));
