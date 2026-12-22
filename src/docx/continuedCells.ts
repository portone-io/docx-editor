/**
 * Writing and editing the cells that continue a vertical merge, which the model holds as the XML
 * the file wrote them in (`schema/continuedCells`).
 *
 * Only the piece an edit names is rewritten, and only where it says something else than it did, so
 * a continuing cell no edit concerned goes back out as the very text it came in as.
 */

import { wAttrValue } from "../ooxml/element";
import {
  childElement,
  type Props,
  propsChild,
  renderProps,
  setChild,
} from "../ooxml/props";
import type { ContinuedCell } from "../schema/continuedCells";
import { gridSpanXml, propsOf } from "./tableProps";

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
