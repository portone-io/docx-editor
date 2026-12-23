// @vitest-environment jsdom
/**
 * Every range of columns of a small table, deleted in the editor's own state, written out and
 * opened again.
 */

import { type EditorState, TextSelection } from "prosemirror-state";
import { isInTable, TableMap } from "prosemirror-tables";
import { describe, expect, it } from "vitest";
import { makeDocx } from "../__testing__/docx";
import { runCommand } from "../__testing__/editing";
import { importDocx } from "../docx/importDocx";
import { undo } from "../editor/commands";
import { editorStateForSession } from "../editor/createEditor";
import {
  cellXml,
  DOWN,
  firstTable,
  ON,
  openedTable,
  plain,
  reopened,
  rowXml,
  selectCells,
  selectedBetween,
  shapeOf,
  TABLES,
  tableXml,
} from "./__testing__/smallTables";
import { deleteColumn } from "./commands";

const DELETABLE: Readonly<Record<string, string>> = {
  ...TABLES,
  "a first column merged over the whole height": tableXml(
    2,
    rowXml(cellXml("tall", DOWN) + cellXml("01")),
    rowXml(cellXml("", ON) + cellXml("11"))
  ),
  "merges beside each other that leave a row bare between two": tableXml(
    4,
    rowXml(["00", "01", "02", "03"].map((text) => cellXml(text)).join("")),
    rowXml(
      cellXml("left", DOWN) +
        cellXml("11") +
        cellXml("12") +
        cellXml("right", DOWN)
    ),
    rowXml(cellXml("", ON) + cellXml("21") + cellXml("22") + cellXml("", ON)),
    rowXml(["30", "31", "32", "33"].map((text) => cellXml(text)).join(""))
  ),
};

function caretInCell(state: EditorState, text: string): EditorState {
  const { selection } = selectedBetween(state, text, text);
  return state.apply(
    state.tr.setSelection(TextSelection.near(state.doc.resolve(selection.from)))
  );
}

/** The state with the grid columns `left` up to `right` selected over the whole height */
function columnsSelected(
  state: EditorState,
  left: number,
  right: number
): EditorState {
  const map = TableMap.get(firstTable(state.doc));
  const last = (map.height - 1) * map.width + right - 1;
  return selectCells(state, map.map[left] + 1, map.map[last] + 1);
}

/** The ranges of columns a selection of whole cells can cover, short of the whole table */
function columnRanges(state: EditorState): [number, number][] {
  const map = TableMap.get(firstTable(state.doc));
  const columns = Array.from({ length: map.width }, (_, index) => index);
  return columns
    .flatMap((left) =>
      columns
        .filter((last) => last >= left)
        .map((last): [number, number] => [left, last + 1])
    )
    .filter(([left, right]) => right - left < map.width);
}

describe.each(Object.entries(DELETABLE))(
  "deleting columns of a table of %s",
  (_, body) => {
    const { doc, session } = importDocx(makeDocx(body));
    const opened = editorStateForSession({ doc, session });
    const table = firstTable(opened.doc);
    const map = TableMap.get(table);

    it("leaves a table that opens again as the same table", () => {
      for (const [left, right] of columnRanges(opened)) {
        const selected = columnsSelected(opened, left, right);
        const at = map.rectBetween(
          ...([
            map.map[left],
            map.map[(map.height - 1) * map.width + right - 1],
          ] as const)
        );
        if (at.left === 0 && at.right === map.width) {
          expect(deleteColumn(selected)).toBe(false);
          continue;
        }
        const deleted = runCommand(selected, deleteColumn);
        const shape = shapeOf(firstTable(deleted.doc));
        expect(shape).toMatchObject({
          width: map.width - (at.right - at.left),
          problems: null,
        });
        const kept = map
          .cellsInRect({
            left: 0,
            top: 0,
            right: map.width,
            bottom: map.height,
          })
          .filter((pos) => {
            const cell = map.findCell(pos);
            return cell.left < at.left || cell.right > at.right;
          })
          .map((pos) => table.nodeAt(pos)?.textContent);
        expect(
          firstTable(deleted.doc).children.flatMap((row) =>
            row.children.map((cell) => cell.textContent)
          )
        ).toEqual(kept);
        expect(shapeOf(reopened(deleted, session))).toEqual(shape);
        expect(isInTable(deleted)).toBe(true);
        expect(deleted.selection.empty).toBe(true);
        expect(runCommand(deleted, undo).doc.eq(opened.doc)).toBe(true);
      }
    });
  }
);

describe("the rows a deleted column leaves with no cell of their own", () => {
  const exact = '<w:trPr><w:trHeight w:val="400" w:hRule="exact"/></w:trPr>';
  const floor = exact.replace("exact", "atLeast");
  const covered = (own: string, trPr = "") =>
    rowXml(cellXml("", ON) + cellXml(own), trPr);
  const top = (trPr = "") => rowXml(cellXml("tall", DOWN) + cellXml("a"), trPr);

  const afterDeleting = (body: string, from: string, to: string) =>
    firstTable(
      runCommand(selectedBetween(openedTable(body), from, to), deleteColumn).doc
    );

  it("go with it, all but the first", () => {
    const body = tableXml(2, top(), covered("b"), covered("c"));
    expect(shapeOf(afterDeleting(body, "a", "c")).rows).toEqual([["tall 1x1"]]);
  });

  it("go where the caret alone names the column", () => {
    const opened = openedTable(tableXml(2, top(), covered("b")));
    const deleted = runCommand(caretInCell(opened, "b"), deleteColumn);
    expect(shapeOf(firstTable(deleted.doc)).rows).toEqual([["tall 1x1"]]);
  });

  const rowAfterJoining = (above: string, below: string) =>
    afterDeleting(tableXml(2, top(above), covered("b", below)), "a", "b").child(
      0
    ).attrs.format;

  it.each([
    ["exact where both were", exact, exact, { rule: "exact", pt: 40 }],
    ["a floor where one was", exact, floor, { rule: "atLeast", pt: 40 }],
    ["a floor where one had none", "", exact, { rule: "atLeast", pt: 20 }],
  ])(
    "leave their height to the row above, %s",
    (_which, above, below, height) => {
      expect(rowAfterJoining(above, below)).toEqual({ height });
    }
  );

  it("leave a header row above them one, which only a merge gives a reason to end", () => {
    const body = tableXml(
      2,
      top("<w:trPr><w:tblHeader/></w:trPr>"),
      covered("b"),
      rowXml(cellXml("c") + cellXml("d"))
    );
    expect(afterDeleting(body, "a", "d").child(0).attrs).toMatchObject({
      trPr: "<w:trPr><w:tblHeader/></w:trPr>",
      format: { repeatHeader: true },
    });
  });

  it.each([
    [
      "carries a marker",
      `${covered("b")}<w:bookmarkStart w:id="1" w:name="here"/>${rowXml(cellXml("c") + cellXml("d"))}<w:bookmarkEnd w:id="1"/>`,
    ],
    [
      "holds a bookmark whole",
      rowXml(
        `<w:bookmarkStart w:id="1" w:name="here"/>${cellXml("", ON)}${cellXml("b")}<w:bookmarkEnd w:id="1"/>`
      ),
    ],
    [
      "is locked against deletion",
      '<w:sdt><w:sdtPr><w:id w:val="4"/><w:lock w:val="sdtLocked"/></w:sdtPr>' +
        `<w:sdtContent>${covered("b")}</w:sdtContent></w:sdt>`,
    ],
  ])("keep the column from being deleted where one %s", (_which, below) => {
    const opened = openedTable(tableXml(2, top(), below));
    expect(deleteColumn(caretInCell(opened, "a"))).toBe(false);
  });

  const contentsLocked = (row: string) =>
    '<w:sdt><w:sdtPr><w:id w:val="4"/><w:lock w:val="contentLocked"/></w:sdtPr>' +
    `<w:sdtContent>${row}</w:sdtContent></w:sdt>`;

  it.each([
    [
      "the row above, which takes the height,",
      [
        rowXml(cellXml("00") + cellXml("01") + cellXml("tall", DOWN)),
        contentsLocked(
          rowXml(cellXml("x", DOWN) + cellXml("y", DOWN) + cellXml("", ON))
        ),
        rowXml(cellXml("", ON) + cellXml("", ON) + cellXml("own")),
      ],
    ],
    [
      "a row further up that a cell reaches down from",
      [
        rowXml(cellXml("00") + cellXml("01") + cellXml("tall", DOWN)),
        contentsLocked(
          rowXml(cellXml("x", DOWN) + cellXml("11") + cellXml("", ON))
        ),
        rowXml(cellXml("", ON) + cellXml("y", DOWN) + cellXml("22")),
        rowXml(cellXml("", ON) + cellXml("", ON) + cellXml("own")),
      ],
    ],
  ])("keep it where %s has locked contents", (_which, rows) => {
    const free = tableXml(3, ...rows).replace("contentLocked", "unlocked");
    expect(deleteColumn(caretInCell(openedTable(free), "own"))).toBe(true);
    expect(
      deleteColumn(caretInCell(openedTable(tableXml(3, ...rows)), "own"))
    ).toBe(false);
  });

  it("do not keep it where the row that would go is free", () => {
    const opened = openedTable(tableXml(2, top(), covered("b")));
    expect(deleteColumn(caretInCell(opened, "a"))).toBe(true);
  });
});

describe("the caret after a column is deleted", () => {
  const rows = [
    rowXml(cellXml("tall", DOWN) + cellXml("a")),
    rowXml(cellXml("", ON) + cellXml("b")),
  ];
  const first = rowXml(cellXml("c") + cellXml("d"));

  it.each([
    ["a", "tall", "the whole table", tableXml(2, ...rows)],
    ["b", "tall", "the whole table", tableXml(2, ...rows)],
    ["a", "tall", "its last rows", tableXml(2, first, ...rows)],
    ["b", "tall", "its last rows", tableXml(2, first, ...rows)],
    ["b", "tall", "its first rows", tableXml(2, ...rows, first)],
    ["21", "20", "no row, from the bottom one", plain(2, 3)],
    ["11", "10", "no row", plain(2, 3)],
    ["10", "11", "no row", plain(2, 3)],
    ["11", "12", "no row", plain(3, 3)],
  ])(
    "goes from %s to %s beside it where it leaves %s bare",
    (from, to, _which, body) => {
      const opened = caretInCell(openedTable(body), from);
      const deleted = runCommand(opened, deleteColumn);
      expect(isInTable(deleted)).toBe(true);
      expect(deleted.selection.empty).toBe(true);
      expect(deleted.selection.$from.parent.textContent).toBe(to);
      const undone = runCommand(deleted, undo);
      expect(undone.selection.eq(opened.selection)).toBe(true);
    }
  );
});

describe("the last column", () => {
  it("cannot be deleted", () => {
    const opened = openedTable(plain(1, 3));
    expect(deleteColumn(caretInCell(opened, "10"))).toBe(false);
  });
});
