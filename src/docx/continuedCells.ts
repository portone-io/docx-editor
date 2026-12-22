/**
 * Writing and editing the cells that continue a vertical merge, which the model holds as the XML
 * the file wrote them in (`schema/continuedCells`).
 *
 * Only the piece an edit names is rewritten, and only where it says something else than it did, so
 * a continuing cell no edit concerned goes back out as the very text it came in as.
 */

import { type TableWidth, widthNumber } from "../model/format";
import { wAttrValue } from "../ooxml/element";
import {
  childElement,
  type Props,
  parsePropsXml,
  propsChild,
  renderProps,
  setChild,
} from "../ooxml/props";
import type { ContinuedCell } from "../schema/continuedCells";
import {
  type CellDefaults,
  type CellFormatEdit,
  editCellProps,
  readTableWidth,
} from "./tableFormatting";
import { gridSpanXml, propsOf, withWidth } from "./tableProps";

/** The cell with its `w:tcPr` rewritten, and the very same text where the rewrite changes nothing */
function withCellProps(
  xml: string,
  rewrite: (tcPr: string) => string | null
): string {
  const cell = propsOf(xml, "w:tc");
  const tcPr = propsChild(cell.children, "tcPr")?.xml;
  // A cell continues a merge only by saying so in its properties, so there is always a fragment
  if (tcPr === undefined) return xml;
  const next = rewrite(tcPr);
  if (next === null || next === tcPr) return xml;
  return renderProps({
    ...cell,
    children: cell.children.map((child) =>
      child.name === "tcPr" ? { ...child, xml: next } : child
    ),
  });
}

function writtenSpan(props: Props): number {
  const val = wAttrValue(childElement(props, "gridSpan")?.attrs ?? [], "val");
  const span = val === null ? 1 : Number.parseInt(val, 10);
  return span > 0 ? span : 1;
}

/**
 * This cell as it goes out under a merge covering that many columns, the markers after it included.
 *
 * Cells of one vertical merge have to span the same grid columns (ECMA-376 Part 1 17.4.84), so the
 * width in columns is the merge's to say and never the cell's.
 */
export function continuedCellXml(
  continued: ContinuedCell,
  colspan: number
): string {
  const xml = withCellProps(continued.xml, (tcPr) => {
    const props = propsOf(tcPr, "w:tcPr");
    return writtenSpan(props) === colspan
      ? null
      : renderProps(setChild(props, "gridSpan", gridSpanXml(props, colspan)));
  });
  return xml + (continued.trailingXml ?? "");
}

/** Each cell through the rewrite, and the very same list where none of them changed */
function rewriteCells(
  cells: readonly ContinuedCell[],
  rewrite: (tcPr: string) => string | null
): readonly ContinuedCell[] {
  const next = cells.map((cell) => {
    const xml = withCellProps(cell.xml, rewrite);
    return xml === cell.xml ? cell : { ...cell, xml };
  });
  return next.every((cell, index) => cell === cells[index]) ? cells : next;
}

/**
 * The continuing cells after the formatting of their merged cell was edited, each edited alike, so
 * that what the user set reads the same down the whole merge and the rest of each cell stays its own.
 */
export function editContinuedCells(
  cells: readonly ContinuedCell[],
  edit: CellFormatEdit,
  defaults: CellDefaults
): readonly ContinuedCell[] {
  return rewriteCells(
    cells,
    (tcPr) => editCellProps(tcPr, edit, defaults)?.tcPr ?? null
  );
}

/** The continuing cells with every width they state put through `resize` */
export function resizeContinuedCells(
  cells: readonly ContinuedCell[],
  resize: (width: TableWidth) => TableWidth
): readonly ContinuedCell[] {
  return rewriteCells(cells, (tcPr) => {
    const width = readTableWidth(parsePropsXml(tcPr), "tcW");
    if (width === null) return null;
    const next = resize(width);
    return next.type === width.type && widthNumber(next) === widthNumber(width)
      ? null
      : renderProps(withWidth(propsOf(tcPr, "w:tcPr"), "tcW", next));
  });
}
