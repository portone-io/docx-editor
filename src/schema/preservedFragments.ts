import type { Node as PMNode } from "prosemirror-model";
import { type PlacedCell, placeCells } from "./continuedCells";

type MarkerAttr = "leadingXml" | "trailingXml";

/**
 * Whether this node is content the editor keeps as it came rather than one it models.
 *
 * The block placeholder declares it as a group; the two inline ones cannot, since their group says
 * where they may stand, so they are named here and asked for by name everywhere else.
 */
export function isPreservedNode(node: PMNode): boolean {
  return (
    node.type.name === "rawInline" ||
    node.type.name === "rawRunContent" ||
    node.type.isInGroup("preserved")
  );
}

/**
 * Visit preserved XML in the order the writer places it around editable content.
 *
 * A cell continuing a vertical merge is visited in the row it is written in, at the position of the
 * cell the merge starts at, since it has none of its own, with the markers after it.
 */
export function visitPreservedFragments(
  doc: PMNode,
  visit: (
    node: PMNode,
    pos: number,
    xml: string | null,
    attr?: MarkerAttr | "continuedCells"
  ) => void
): void {
  const visitAttr = (node: PMNode, pos: number, attr: MarkerAttr) => {
    const xml = node.attrs[attr];
    if (typeof xml === "string" && xml.length > 0) {
      visit(node, pos, xml, attr);
    }
  };
  const walk = (node: PMNode, pos: number) => {
    if (isPreservedNode(node)) {
      visit(
        node,
        pos,
        typeof node.attrs.xml === "string" ? node.attrs.xml : null
      );
    }
    if (node.type.name === "table") {
      walkTable(node, pos);
      return;
    }
    node.forEach((child, offset) => {
      walk(child, pos + 1 + offset);
    });
  };
  const walkCell = (placed: PlacedCell, start: number) => {
    const pos = start + placed.offset;
    if (placed.role === "start") {
      walk(placed.cell, pos);
      visitAttr(placed.cell, pos, "trailingXml");
    } else if (placed.continued !== null) {
      const { xml, trailingXml } = placed.continued;
      visit(placed.cell, pos, xml + (trailingXml ?? ""), "continuedCells");
    }
  };
  const claimed = new Set<string>();
  const walkTable = (table: PMNode, pos: number) => {
    visitAttr(table, pos, "leadingXml");
    const { rows } = placeCells(table, claimed);
    table.forEach((row, offset, index) => {
      const rowPos = pos + 1 + offset;
      visitAttr(row, rowPos, "leadingXml");
      for (const placed of rows[index]) walkCell(placed, pos + 1);
      visitAttr(row, rowPos, "trailingXml");
    });
  };
  doc.descendants((node, pos) => {
    walk(node, pos);
    return false;
  });
}
