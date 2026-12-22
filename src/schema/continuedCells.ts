/**
 * The cells that continue a vertical merge, which the model holds on the cell the merge starts at.
 *
 * The grid holds one cell per merge, so a continuing cell has no node. What the file wrote for it
 * rides on the starting cell, which every edit to the merge goes through, and names the row it
 * stands in by that row's `key` rather than by counting: a row put in, taken out or moved then
 * leaves every other cell where it was.
 */

import { type Attrs, Fragment, type Node as PMNode } from "prosemirror-model";
import { spanCount } from "../model/format";
import { wAttrValue } from "../ooxml/element";
import { childElement, parseProps, propsChild } from "../ooxml/props";
import { COMMENT_RANGE_MARKERS } from "../ooxml/rangeMarkers";
import { annotationTags, readTag } from "../ooxml/tagScan";

export interface ContinuedCell {
  /** The `key` of the row the file wrote this cell in */
  readonly row: number;
  /** The grid column it opened at, which with the row tells one continuing cell from another */
  readonly column: number;
  /** The whole `<w:tc>...</w:tc>` XML */
  readonly xml: string;
  /** The markers that stood between this cell and the next one, under the row */
  readonly trailingXml: string | null;
}

const NONE: readonly ContinuedCell[] = [];

function isContinuedCell(value: unknown): value is ContinuedCell {
  return (
    typeof value === "object" &&
    value !== null &&
    "row" in value &&
    typeof value.row === "number" &&
    "column" in value &&
    typeof value.column === "number" &&
    "xml" in value &&
    typeof value.xml === "string" &&
    "trailingXml" in value &&
    (value.trailingXml === null || typeof value.trailingXml === "string")
  );
}

export function toContinuedCells(value: unknown): readonly ContinuedCell[] {
  if (!Array.isArray(value)) return NONE;
  const cells: readonly unknown[] = value;
  return cells.filter(isContinuedCell);
}

/** Whether this `w:tc` says it continues the merge above it, which is the only cell held this way */
export function continuesMerge(xml: string): boolean {
  const cell = parseProps(xml);
  const tcPr = cell && propsChild(cell.children, "tcPr");
  const props = tcPr ? parseProps(tcPr.xml) : null;
  if (props === null || !propsChild(props.children, "vMerge")) return false;
  const vMerge = childElement(props, "vMerge");
  return vMerge !== null && wAttrValue(vMerge.attrs, "val") !== "restart";
}

function nameOf({ row, column }: ContinuedCell): string {
  return `${row}:${column}`;
}

/** One `w:tc` a table is written as: a cell of the model, or a row that cell reaches down into */
export type PlacedCell = {
  readonly cell: PMNode;
  /** Where the cell of the model stands within the content of the table */
  readonly offset: number;
} & (
  | { readonly role: "start" }
  /** `continued` is null where no cell of the file goes out here, so one has to be made */
  | { readonly role: "continue"; readonly continued: ContinuedCell | null }
);

export interface PlacedTable {
  readonly rows: readonly (readonly PlacedCell[])[];
  /** Whether a merge reaches past the last row */
  readonly overlong: boolean;
}

/** A merged cell that reaches into the rows below */
interface Covering {
  readonly cell: PMNode;
  readonly offset: number;
  readonly continued: ReadonlyMap<number, ContinuedCell>;
  rowsLeft: number;
}

function covering(cell: PMNode, offset: number, rowsLeft: number): Covering {
  const continued = new Map(
    toContinuedCells(cell.attrs.continuedCells).map((entry) => [
      entry.row,
      entry,
    ])
  );
  return { cell, offset, continued, rowsLeft };
}

/**
 * Every cell each row is written with, from the left, the ones continuing a merge from above among
 * them.
 *
 * An edit can leave several merges carrying one cell of the file, and the first of them reached
 * owns it. A caller going through several tables hands each the same `claimed`, so that a copy of
 * a table standing further down is told it owns none.
 */
export function placeCells(
  table: PMNode,
  claimed: Set<string> = new Set()
): PlacedTable {
  const claim = (entry: ContinuedCell | undefined): ContinuedCell | null => {
    if (entry === undefined || claimed.has(nameOf(entry))) return null;
    claimed.add(nameOf(entry));
    return entry;
  };
  const reaching = new Map<number, Covering>();
  const rows: PlacedCell[][] = [];
  table.forEach((row, rowOffset) => {
    const placed: PlacedCell[] = [];
    let column = 0;
    let next = 0;
    let offset = rowOffset + 1;
    for (;;) {
      const cover = reaching.get(column);
      if (cover) {
        placed.push({
          role: "continue",
          cell: cover.cell,
          offset: cover.offset,
          continued: claim(cover.continued.get(row.attrs.key)),
        });
        cover.rowsLeft -= 1;
        if (cover.rowsLeft === 0) reaching.delete(column);
        column += spanCount(cover.cell.attrs.colspan);
        continue;
      }
      if (next >= row.childCount) break;
      const cell = row.child(next);
      placed.push({ role: "start", cell, offset });
      const rowspan = spanCount(cell.attrs.rowspan);
      if (rowspan > 1) {
        reaching.set(column, covering(cell, offset, rowspan - 1));
      }
      next += 1;
      offset += cell.nodeSize;
      column += spanCount(cell.attrs.colspan);
    }
    rows.push(placed);
  });
  return { rows, overlong: reaching.size > 0 };
}

/** The table without the continuing cells another table has claimed already */
export function withoutClaimedCells(
  table: PMNode,
  claimed: ReadonlySet<string>
): PMNode {
  let lost = false;
  const rows = table.children.map((row) =>
    row.copy(
      Fragment.fromArray(
        row.children.map((cell) => {
          const held = toContinuedCells(cell.attrs.continuedCells);
          const kept = held.filter((entry) => !claimed.has(nameOf(entry)));
          if (kept.length === held.length) return cell;
          lost = true;
          const attrs = { ...cell.attrs, continuedCells: kept };
          return cell.type.create(attrs, cell.content, cell.marks);
        })
      )
    )
  );
  return lost ? table.copy(Fragment.fromArray(rows)) : table;
}

const COMMENT_MARKUP: ReadonlySet<string> = new Set([
  ...COMMENT_RANGE_MARKERS,
  "commentReference",
]);

/**
 * Where the closing tag of an element ends that holds nothing but the stretch from `from` to `to`,
 * and null where the stretch does not fill one.
 */
function filledUntil(xml: string, from: number, to: number): number | null {
  if (!xml.startsWith("</", to)) return null;
  const opened = readTag(xml, xml.lastIndexOf("<", from - 1));
  const closing = readTag(xml, to);
  const filled =
    opened?.kind === "open" &&
    opened.end === from &&
    opened.name === closing?.name;
  return filled ? closing.end : null;
}

/**
 * The text without the markup of the comments `taken` names, and each piece taken out with how
 * long the text before it came to.
 *
 * An element left with nothing in it closes itself, which is how it is written once read again.
 */
function cutComments(
  xml: string,
  taken: (id: string | null) => boolean
): { text: string; cuts: { id: string | null; at: string }[] } {
  const cuts: { id: string | null; at: string }[] = [];
  const pieces: string[] = [];
  let length = 0;
  let cut = { from: 0, to: 0 };
  const keepUntil = (next: number) => {
    const filled = filledUntil(xml, cut.from, cut.to);
    if (filled !== null) {
      pieces.push(pieces.pop()?.slice(0, -1) ?? "", "/>");
      length += 1;
    }
    const piece = xml.slice(filled ?? cut.to, next);
    pieces.push(piece);
    length += piece.length;
  };
  for (const { id, from, to } of annotationTags(xml, COMMENT_MARKUP)) {
    if (!taken(id)) continue;
    if (from === cut.to) {
      cut = { from: cut.from, to };
    } else {
      keepUntil(from);
      cut = { from, to };
    }
    cuts.push({ id, at: `${length}:${xml.slice(from, to)}` });
  }
  keepUntil(xml.length);
  return { text: pieces.join(""), cuts };
}

/**
 * Every comment marker and reference in these cells, by comment id, and where in the text it is.
 *
 * The place is counted with every comment taken out, so that deleting one of them moves none of
 * the others.
 */
export function commentsMarkedIn(
  cells: readonly ContinuedCell[]
): { id: string | null; at: string }[] {
  return cells.flatMap(({ xml, trailingXml }, index) =>
    [xml, trailingXml ?? ""].flatMap((held, part) =>
      cutComments(held, () => true).cuts.map(({ id, at }) => ({
        id,
        at: `${index}.${part}:${at}`,
      }))
    )
  );
}

/**
 * The cells without the markers and the references of the comments `taken` names, and the very same
 * list where they hold none.
 */
export function withoutCommentMarkup(
  cells: readonly ContinuedCell[],
  taken: (id: string | null) => boolean
): readonly ContinuedCell[] {
  const next = cells.map((cell) => {
    const xml = cutComments(cell.xml, taken).text;
    const trailingXml = cutComments(cell.trailingXml ?? "", taken).text || null;
    return xml === cell.xml && trailingXml === cell.trailingXml
      ? cell
      : { ...cell, xml, trailingXml };
  });
  return next.every((cell, index) => cell === cells[index]) ? cells : next;
}

/**
 * The attrs of a copy of this node, which claims none of the cells the file wrote.
 *
 * A copied merge is written with cells of its own, so what a continuing cell holds, its paragraph
 * identifiers and range markers among it, never goes out twice.
 */
export function withoutContinuedCells(node: PMNode): Attrs {
  switch (node.type.name) {
    case "tableRow":
      return node.attrs.key === null
        ? node.attrs
        : { ...node.attrs, key: null };
    case "tableCell":
      return node.attrs.continuedCells === null
        ? node.attrs
        : { ...node.attrs, continuedCells: null };
    default:
      return node.attrs;
  }
}
