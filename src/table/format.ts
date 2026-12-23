/**
 * Newly created cells and rows inherit only the formatting of the cell or row they
 * are based on. Values that have to be recomputed from the grid (colspan, rowspan,
 * colwidth) are not inherited.
 *
 * What that comes to per attr is `docx/cloning`, which answers the same question for a
 * paragraph an edit makes out of another paragraph.
 */

import type { Node as PMNode } from "prosemirror-model";
import {
  CLONE_POLICIES,
  type CloneSide,
  newCellParagraphAttrs,
} from "../docx/cloning";
import { cellRunProps, withMarkRunProps } from "../docx/paragraphMark";
import { type GridRect, withoutRepeatedHeader } from "../docx/tableFormatting";
import { toRowFormat } from "../model/format";

export type NodeAttrs = Record<string, unknown>;

export type { GridRect };

/** Only the parts of what `selectedRect()` returns that are actually used here */
export interface TableGridMap {
  width: number;
  height: number;
  map: number[];
  colCount(pos: number): number;
  positionAt(row: number, col: number, table: PMNode): number;
  /** The coordinates the cell at this position covers, merges included */
  findCell(pos: number): GridRect;
  /** The positions of the cells the block covers, each one listed once */
  cellsInRect(rect: GridRect): number[];
}

export interface TableRect extends GridRect {
  map: TableGridMap;
  table: PMNode;
  tableStart: number;
}

function isNumberArray(value: unknown): value is number[] {
  return (
    Array.isArray(value) && value.every((entry) => typeof entry === "number")
  );
}

/** The list of on-screen widths. `prosemirror-tables` uses it for column resizing */
export function colwidthOf(cell: PMNode): number[] | null {
  const value: unknown = cell.attrs.colwidth;
  return isNumberArray(value) ? value : null;
}

/**
 * Copies only the formatting of the reference cell. Values passed in `overrides` win. The side is
 * `before` for the reference cell itself, still standing after a merge or a split
 */
export function inheritCellAttrs(
  cell: PMNode,
  overrides: NodeAttrs = {},
  side: CloneSide = "copy"
): NodeAttrs {
  return { ...CLONE_POLICIES.tableCell.attrs(cell, side), ...overrides };
}

/** The cell's first paragraph holding text, or its first where none does. null for one holding none */
function leadingParagraph(cell: PMNode): PMNode | null {
  const paragraphs: PMNode[] = [];
  cell.descendants((node) => {
    if (node.type.name === "paragraph") paragraphs.push(node);
    return !node.isTextblock;
  });
  return (
    paragraphs.find((paragraph) => paragraph.textContent !== "") ??
    paragraphs[0] ??
    null
  );
}

/**
 * The empty paragraph a cell of a new row starts with, made like the leading paragraph of the
 * reference cell and written in the look of its text. null for a cell holding no paragraph.
 */
export function inheritCellParagraph(cell: PMNode): PMNode | null {
  const source = leadingParagraph(cell);
  if (!source) return null;
  const attrs = newCellParagraphAttrs(source);
  const pPr = withMarkRunProps(attrs.pPr, cellRunProps(cell, source));
  return source.type.create({ ...attrs, pPr });
}

/** The same for a cell of a new column, which takes the look of the text alone */
export function inheritCellText(cell: PMNode): PMNode | null {
  const source = leadingParagraph(cell);
  if (!source) return null;
  const pPr = withMarkRunProps(null, cellRunProps(cell, source));
  return source.type.create({ pPr });
}

/**
 * Copies only the formatting of the reference row. `null` when there is no reference
 * row, meaning the schema defaults should be used
 */
export function inheritRowAttrs(row: PMNode | null): NodeAttrs | null {
  return row ? CLONE_POLICIES.tableRow.attrs(row, "copy") : null;
}

/** The attrs of a row with its place among the table's header rows taken away */
export function bodyRowAttrs(attrs: NodeAttrs): NodeAttrs {
  const { trPr, format } = attrs;
  return {
    ...attrs,
    trPr: typeof trPr === "string" ? withoutRepeatedHeader(trPr) : trPr,
    format: toRowFormat({ ...toRowFormat(format), repeatHeader: false }),
  };
}
