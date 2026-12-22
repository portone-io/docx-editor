import type { Node as PMNode } from "prosemirror-model";
import type { Transaction } from "prosemirror-state";
import { editRowHeight, editRowHeightFloor } from "../docx/tableFormatting";
import {
  type RowHeight,
  repeatsHeader,
  spanCount,
  toRowFormat,
} from "../model/format";
import { markerFragments } from "../schema/preservedFragments";
import { bodyRowAttrs, type NodeAttrs } from "./format";
import { rowPositionAt } from "./rowResize";

interface PlacedCell {
  pos: number;
  cell: PMNode;
}

/** The cells of the rows above that reach down into this one */
function cellsReachingInto(
  table: PMNode,
  tablePos: number,
  row: number
): PlacedCell[] {
  const cells: PlacedCell[] = [];
  table.forEach((above, offset, index) => {
    if (index >= row) return;
    above.forEach((cell, cellOffset) => {
      if (index + spanCount(cell.attrs.rowspan) <= row) return;
      // The table and the row each open a node ahead of the cell
      cells.push({ pos: tablePos + offset + cellOffset + 2, cell });
    });
  });
  return cells;
}

/** The rows whose every grid column is covered by a cell reaching down from above, topmost first */
function bareRows(table: PMNode, width: number): number[] {
  const covered = Array.from({ length: table.childCount }, () => 0);
  table.forEach((row, _offset, index) => {
    row.forEach(({ attrs }) => {
      const end = Math.min(index + spanCount(attrs.rowspan), covered.length);
      for (let below = index + 1; below < end; below += 1) {
        covered[below] += spanCount(attrs.colspan);
      }
    });
  });
  return covered.flatMap((columns, row) => (columns === width ? [row] : []));
}

/** Whether a range marker stands beside the cells of this row or after the row */
function carriesMarker(row: PMNode): boolean {
  return [row, ...row.children].some(({ attrs }) =>
    [attrs.leadingXml, attrs.trailingXml].some(
      (xml) => typeof xml === "string" && markerFragments(xml).length > 0
    )
  );
}

function heightOf(row: PMNode): RowHeight | undefined {
  return toRowFormat(row.attrs.format)?.height;
}

/** What left the rows bare: a merge moves their text up into the cell above, a deletion moves none */
type BaringEdit = "merge" | "deletion";

/**
 * What the row above carries once the row below has gone into it, both heights among it.
 *
 * After a merge the texts of both stand one above the other. An exact height would cut them off,
 * so the height is a floor, and a header row would repeat body text on every page, so the row
 * stays one only where both were. A deletion gives neither reason, and the row above stays as it
 * was: a header row, and of an exact height where both were.
 */
function joinedRowAttrs(
  above: PMNode,
  below: PMNode,
  edit: BaringEdit
): NodeAttrs {
  const merged = edit === "merge";
  const leavesHeader =
    merged &&
    repeatsHeader(above.attrs.format) &&
    !repeatsHeader(below.attrs.format);
  const attrs = leavesHeader ? bodyRowAttrs(above.attrs) : above.attrs;
  const heights = [heightOf(above), heightOf(below)];
  const exact = !merged && heights.every((height) => height?.rule === "exact");
  const writeHeight = exact ? editRowHeight : editRowHeightFloor;
  const { trPr } = attrs;
  const edited = writeHeight(
    typeof trPr === "string" ? trPr : null,
    heights.reduce((sum, height) => sum + (height?.pt ?? 0), 0)
  );
  return edited
    ? { ...attrs, trPr: edited.trPr, format: toRowFormat(edited.format) }
    : attrs;
}

/**
 * Takes each row an edit left with no cell of its own into the row above it: one the cells
 * reaching down from above cover over the whole width of the grid.
 *
 * Neither the model nor a file opened into it holds a row whose every cell continues a merge
 * (`docx/importTable`), and upstream fills such a row with a new cell, which stands past the edge
 * of the grid. The cells reaching down through the row are one row shorter without it.
 *
 * `false` where such a row carried a range marker, a bookmark standing whole among them: the texts
 * a merge moves up stay, so the bookmark around them may not go with the row.
 */
export function joinBareRows(
  tr: Transaction,
  tableStart: number,
  width: number,
  edit: BaringEdit
): boolean {
  const tablePos = tableStart - 1;
  const opened = tr.before.nodeAt(tablePos);
  const edited = tr.doc.nodeAt(tablePos);
  if (!opened || !edited) return false;

  const bare = bareRows(edited, width);
  if (bare.some((row) => carriesMarker(opened.child(row)))) return false;
  for (const row of bare.reverse()) {
    const table = tr.doc.nodeAt(tablePos);
    if (!table) return false;
    for (const { pos, cell } of cellsReachingInto(table, tablePos, row)) {
      tr.setNodeMarkup(pos, null, {
        ...cell.attrs,
        rowspan: spanCount(cell.attrs.rowspan) - 1,
      });
    }
    const rowPos = rowPositionAt(tablePos, table, row);
    tr.delete(rowPos, rowPos + table.child(row).nodeSize);
    tr.setNodeMarkup(
      rowPositionAt(tablePos, table, row - 1),
      null,
      joinedRowAttrs(table.child(row - 1), table.child(row), edit)
    );
  }
  return true;
}
