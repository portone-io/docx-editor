/**
 * Rebuilds an edited table back into OOXML.
 *
 * The editor model holds a vertical merge as a single `rowspan` on the starting cell, but docx has to
 * write a cell out on every continuing row. The one the file wrote there goes back out as it came,
 * and a row the merge has reached since then is given an empty one.
 *
 * A cell's `<w:tcPr>` is taken from the original with only the merge counts and the width swapped in.
 * That way, when a horizontal merge shrinks from two cells to one, the `w:gridSpan` goes away with it.
 */

import type { Node as PMNode } from "prosemirror-model";
import { spanCount, toGridCols, toTableWidth } from "../model/format";
import { elementXml, openTagXml } from "../ooxml/element";
import { DocxExportError } from "../ooxml/errors";
import { wName } from "../ooxml/names";
import { propsChild, renderProps, setChild } from "../ooxml/props";
import { ST_TwipsMeasure } from "../ooxml/simpleTypes";
import { type PlacedCell, placeCells } from "../schema/continuedCells";
import { continuedCellXml } from "./continuedCells";
import type { ExportRefs } from "./exportRefs";
import { sdtXml } from "./sdt";
import { rawAttrsOf } from "./serializeParagraph";
import type { BlockWriter } from "./serializeSdtBlock";
import { gridSpanXml, modelled, propsOf, withWidth } from "./tableProps";

function tablePropsXml(table: PMNode): string {
  const props = propsOf(table.attrs.tblPr, "w:tblPr");
  const width = toTableWidth(table.attrs.tblW);
  // CT_Tbl requires tblPr even when the table has no properties (ECMA-376 Part 1, Annex A.1).
  return (
    renderProps(withWidth(props, "tblW", width)) ||
    elementXml(wName("tblPr"), [])
  );
}

/**
 * The grid, built fresh from the column widths the model holds, closed by the revision markup the
 * file arrived with.
 *
 * CT_TblGrid is `gridCol*` followed by an optional `tblGridChange` (ECMA-376 Part 1 17.4.48), so
 * the record of an earlier grid goes back where it stood however many columns now precede it. It
 * says what the grid was before it was last revised, which a column edit here does not change.
 */
function tableGridXml(table: PMNode): string {
  const gridCols = toGridCols(table.attrs.gridCols);
  const gridChange =
    typeof table.attrs.gridChange === "string" ? table.attrs.gridChange : "";
  if (gridCols.length === 0 && gridChange === "") return "";
  const cols = gridCols
    .map((w) => {
      // Unit conversion can produce fractional twips, but the count written here must be whole.
      const width = ST_TwipsMeasure.format(Math.round(w));
      if (width === null) {
        throw new DocxExportError(
          "invalid-table",
          "a grid column has no writable width"
        );
      }
      return elementXml(wName("gridCol"), [[wName("w"), width]]);
    })
    .join("");
  return elementXml(wName("tblGrid"), [], [cols + gridChange]);
}

function cellPropsXml(cell: PMNode, role: PlacedCell["role"]): string {
  const props = propsOf(cell.attrs.tcPr, "w:tcPr");
  const colspan = spanCount(cell.attrs.colspan);
  const rowspan = spanCount(cell.attrs.rowspan);

  // A continuing cell made here is written from the starting cell's properties, so it has nothing
  // of its own to keep, and keeping the starting cell's would copy it down the whole merge
  const vMerge =
    role === "continue"
      ? elementXml(wName("vMerge"), [])
      : rowspan > 1
        ? modelled(
            "vMerge",
            [[wName("val"), "restart"]],
            propsChild(props.children, "vMerge")?.xml
          )
        : null;

  const spanned = setChild(props, "gridSpan", gridSpanXml(props, colspan));
  const merged = setChild(spanned, "vMerge", vMerge);
  const width = toTableWidth(cell.attrs.tcW);
  return renderProps(withWidth(merged, "tcW", width));
}

/**
 * The markers a table, a row or a cell carries, or nothing where it carries none.
 *
 * `w:tbl` and `w:tr` have no node to keep such an element in (`docx/importPolicy`), so it rides on
 * the child before it and goes back exactly where it stood: after that child, ahead of the next.
 */
function markerXml(node: PMNode, attr: "leadingXml" | "trailingXml"): string {
  const xml: unknown = node.attrs[attr];
  return typeof xml === "string" ? xml : "";
}

/**
 * Puts the content control that wrapped this row or cell in the original back around it, and hands
 * back the XML untouched where none did.
 */
function wrapInSdt(xml: string, node: PMNode): string {
  const prefix: unknown = node.attrs.sdtPrefix;
  return typeof prefix === "string" ? sdtXml(prefix, xml) : xml;
}

/**
 * A cell the model holds, inside whatever wrapped it, with the markers that stood after it.
 *
 * Both belong to the cell alone, so the cells made for the rows its merge continues into carry
 * neither.
 */
function startCellXml(
  cell: PMNode,
  refs: ExportRefs,
  writeBlock: BlockWriter
): string {
  const xml =
    openTagXml(wName("tc"), rawAttrsOf(cell.attrs.tcAttrs)) +
    cellPropsXml(cell, "start") +
    cell.children.map((block) => writeBlock(block, refs)).join("") +
    "</w:tc>";
  return wrapInSdt(xml, cell) + markerXml(cell, "trailingXml");
}

/** A continuing cell for a row the file wrote none in, which only holds the spot */
function madeContinuedCellXml(cell: PMNode): string {
  return (
    openTagXml(wName("tc"), rawAttrsOf(cell.attrs.tcAttrs)) +
    cellPropsXml(cell, "continue") +
    elementXml(wName("p"), []) +
    "</w:tc>"
  );
}

function placedCellXml(
  placed: PlacedCell,
  refs: ExportRefs,
  writeBlock: BlockWriter
): string {
  if (placed.role === "start") {
    return startCellXml(placed.cell, refs, writeBlock);
  }
  return placed.continued === null
    ? madeContinuedCellXml(placed.cell)
    : continuedCellXml(placed.continued, spanCount(placed.cell.attrs.colspan));
}

function rowXml(
  row: PMNode,
  placed: readonly PlacedCell[],
  refs: ExportRefs,
  writeBlock: BlockWriter
): string {
  const cells = placed
    .map((cell) => placedCellXml(cell, refs, writeBlock))
    .join("");
  const tblPrEx: unknown = row.attrs.tblPrEx;
  const trPr: unknown = row.attrs.trPr;
  // Inside a row the table property exceptions come ahead of the row properties, and CT_Row takes
  // its markers only after both of them
  const xml =
    openTagXml(wName("tr"), rawAttrsOf(row.attrs.trAttrs)) +
    (typeof tblPrEx === "string" ? tblPrEx : "") +
    (typeof trPr === "string" ? trPr : "") +
    markerXml(row, "leadingXml") +
    cells +
    "</w:tr>";
  // The markers a row carries stood at the table's own level, after the row and outside whatever
  // wrapped it
  return wrapInSdt(xml, row) + markerXml(row, "trailingXml");
}

/**
 * A cell takes exactly the blocks the body takes, so the caller hands over the writer for its own
 * level: a table may stand inside a content control as a control may stand inside a table, and
 * neither writer may import the other.
 */
export function serializeTable(
  table: PMNode,
  refs: ExportRefs,
  writeBlock: BlockWriter
): string {
  const { rows: placed, overlong } = placeCells(table);
  const rows = table.children
    .map((row, index) => rowXml(row, placed[index], refs, writeBlock))
    .join("");
  // A merge left over unconsumed means the grid is out of alignment, so we do not let it pass quietly
  if (overlong) {
    throw new DocxExportError(
      "invalid-table",
      "a vertical merge in the table reaches past the last row"
    );
  }
  return (
    openTagXml(wName("tbl"), rawAttrsOf(table.attrs.tblAttrs)) +
    tablePropsXml(table) +
    tableGridXml(table) +
    markerXml(table, "leadingXml") +
    rows +
    "</w:tbl>"
  );
}
