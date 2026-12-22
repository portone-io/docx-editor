import type { Fragment, Node as PMNode } from "prosemirror-model";
import { W_NS } from "../ooxml/names";
import { parseProps } from "../ooxml/props";
import {
  COMMENT_RANGE_MARKERS,
  PERMISSION_MARKERS,
  RANGE_MARKERS,
} from "../ooxml/rangeMarkers";
import { annotationTags, parseAttrs } from "../ooxml/tagScan";
import {
  type PlacedCell,
  placeCells,
  toContinuedCells,
} from "./continuedCells";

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
 * cell the merge starts at, since it has none of its own, with the markers after it. `writtenAt` is
 * then the spot in that row.
 */
export function visitPreservedFragments(
  doc: PMNode | Fragment,
  visit: (
    node: PMNode,
    pos: number,
    xml: string | null,
    attr?: MarkerAttr | "continuedCells",
    writtenAt?: number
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
  /** Visits one cell written at this spot, and answers the spot after it */
  const walkCell = (placed: PlacedCell, start: number, at: number): number => {
    const { cell, offset } = placed;
    const pos = start + offset;
    if (placed.role === "start") {
      walk(cell, pos);
      visitAttr(cell, pos, "trailingXml");
      return pos + cell.nodeSize;
    }
    if (placed.continued !== null) {
      const { xml, trailingXml } = placed.continued;
      visit(cell, pos, xml + (trailingXml ?? ""), "continuedCells", at);
    }
    return at;
  };
  const claimed = new Set<string>();
  const walkTable = (table: PMNode, pos: number) => {
    visitAttr(table, pos, "leadingXml");
    const { rows } = placeCells(table, claimed);
    table.forEach((row, offset, index) => {
      const rowPos = pos + 1 + offset;
      visitAttr(row, rowPos, "leadingXml");
      let at = rowPos + 1;
      for (const placed of rows[index]) at = walkCell(placed, pos + 1, at);
      visitAttr(row, rowPos, "trailingXml");
    });
  };
  doc.descendants((node, pos) => {
    walk(node, pos);
    return false;
  });
}

/**
 * Whether the deletion guard answers for this fragment.
 *
 * `docx/importPolicy` decides that when the document is opened and bakes the answer into the
 * node, so the rule lives in one place and this layer reads it rather than matching element names
 * against a pattern of its own.
 */
export function isGuardedFragment(node: PMNode): boolean {
  return node.attrs.guarded === true;
}

/**
 * A block opened from the body carries no XML of its own but names the fragment it stands for
 * (`docx/importPreserved`), so what tells two markers apart is read from both.
 */
function preservedSignature(node: PMNode): string {
  return `${node.type.name}:${node.attrs.name}:${node.attrs.srcId}:${node.attrs.xml}`;
}

const rangeMarkers = new Set([
  ...RANGE_MARKERS,
  ...PERMISSION_MARKERS,
  ...COMMENT_RANGE_MARKERS,
]);

/** Table attributes hold both range markers and disposable producer traces. */
export function markerFragments(xml: string): string[] {
  const children = parseProps(`<markers>${xml}</markers>`)?.children ?? [];
  return children.flatMap((child) => {
    if (!rangeMarkers.has(child.name)) return [];
    const props = parseProps(child.xml);
    if (!props) return [];
    const prefixEnd = props.tag.indexOf(":");
    const binding =
      prefixEnd < 0 ? "xmlns" : `xmlns:${props.tag.slice(0, prefixEnd)}`;
    const namespace = parseAttrs(props.attrs ?? "")?.find(
      ([name]) => name === binding
    )?.[1];
    // An inherited binding is supplied by the original document. Explicit foreign bindings
    // do not turn a foreign element with the same local name into a Word range marker.
    if (namespace !== undefined && namespace !== W_NS) return [];
    return [child.xml];
  });
}

/**
 * The comment markers are left out: a comment is taken away through its own nodes, and an edit to
 * the merge may shorten its range as an edit to any other text may.
 */
const guardedRanges = new Set([...RANGE_MARKERS, ...PERMISSION_MARKERS]);

/** The range markers standing in this XML, at any depth */
function hiddenMarkers(xml: string): string[] {
  return annotationTags(xml, guardedRanges).map(({ from, to }) =>
    xml.slice(from, to)
  );
}

/**
 * The node without the range markers riding along on it, but for those `stays` answers for. The
 * comment markers are left as they are.
 */
export function withoutCarriedMarkers(
  node: PMNode,
  stays: (xml: string) => boolean
): PMNode {
  const without = (held: unknown) =>
    typeof held === "string"
      ? hiddenMarkers(held)
          .filter((marker) => !stays(marker))
          .reduce((xml, marker) => xml.replace(marker, ""), held) || null
      : held;
  const { leadingXml, trailingXml } = node.attrs;
  const left = {
    leadingXml: without(leadingXml),
    trailingXml: without(trailingXml),
  };
  return left.leadingXml === leadingXml && left.trailingXml === trailingXml
    ? node
    : node.type.create({ ...node.attrs, ...left }, node.content, node.marks);
}

const markersByCells = new WeakMap<object, boolean>();

/** Read once per list, since a keystroke in the cell carrying one asks about it again */
export function hidesMarkers(node: PMNode): boolean {
  const held: unknown = node.attrs.continuedCells;
  if (typeof held !== "object" || held === null) return false;
  const known = markersByCells.get(held);
  if (known !== undefined) return known;
  const hides = toContinuedCells(held).some(
    ({ xml, trailingXml }) =>
      hiddenMarkers(xml + (trailingXml ?? "")).length > 0
  );
  markersByCells.set(held, hides);
  return hides;
}

/** Whether this is one end of a range standing inside a paragraph, the one guarded thing hidden there */
export function isRangeMarker(node: PMNode): boolean {
  return (
    node.type.name === "rawInline" &&
    isGuardedFragment(node) &&
    node.attrs.display === "hidden"
  );
}

/** Which range a marker is one end of */
export interface RangeEnd {
  /** What both ends of the range answer to and no other marker does */
  range: string;
  closes: boolean;
  /** Whether it is a bookmark's, which goes with its text. No other range does */
  bookmark: boolean;
  name: string | null;
}

/** null for XML that is no marker, or a marker without the id its other end is known by */
function rangeEndOf(xml: string | null): RangeEnd | null {
  const props = xml === null ? null : parseProps(xml);
  const [, element, side] = /([^:]+)(Start|End)$/.exec(props?.tag ?? "") ?? [];
  if (element === undefined) return null;
  const attr = (local: string) =>
    parseAttrs(props?.attrs ?? "")?.find(
      ([name]) => name.slice(name.indexOf(":") + 1) === local
    )?.[1] ?? null;
  const id = attr("id");
  if (id === null) return null;
  return {
    range: `${element}:${id}`,
    closes: side === "End",
    bookmark: element === "bookmark",
    name: attr("name"),
  };
}

/** What a node says of the range it is an end of, parsed once however often the document is walked */
const endsRead = new WeakMap<PMNode, RangeEnd | null>();

function endOf(node: PMNode, xml: string | null): RangeEnd | null {
  const read = endsRead.get(node);
  if (read !== undefined) return read;
  const end = rangeEndOf(xml);
  endsRead.set(node, end);
  return end;
}

/** One thing no edit may simply drop, and the stretch it stands at */
export interface GuardedEntry {
  /** Everything about it that has to read the same after a change as before it */
  signature: string;
  from: number;
  to: number;
  /** The node it is, null for XML riding along on a table, a row or a cell */
  node: PMNode | null;
  /** What it is written as, null for a block that only names its fragment of the file */
  xml: string | null;
  end: RangeEnd | null;
}

/** A marker riding along as XML of its own, written at this spot */
function carriedEntry(xml: string, at: number): GuardedEntry {
  return {
    signature: `marker:${xml}`,
    from: at,
    to: at,
    node: null,
    xml,
    end: rangeEndOf(xml),
  };
}

/**
 * The ends of the ranges that stand whole among these markers, all of them under a vertical merge.
 *
 * Such a range goes whole when the cells holding it do and leaves nothing dangling. Those cells are
 * on no page, so refusing an edit over it would refuse it over something the user has no way to
 * find.
 */
function endsOfWholeRanges(hidden: readonly GuardedEntry[]): Set<GuardedEntry> {
  const open = new Map<string, GuardedEntry>();
  const whole = new Set<GuardedEntry>();
  for (const entry of hidden) {
    if (entry.end === null) continue;
    const { range, closes } = entry.end;
    const start = open.get(range);
    if (!closes) open.set(range, entry);
    else if (start) {
      whole.add(start).add(entry);
      open.delete(range);
    }
  }
  return whole;
}

/**
 * Everything the preserved guard answers for, in the order the writer places it. A range standing
 * whole under a vertical merge is not among it (`endsOfWholeRanges`).
 */
export function guardedEntries(doc: PMNode | Fragment): GuardedEntry[] {
  const found: GuardedEntry[] = [];
  const hidden: GuardedEntry[] = [];
  visitPreservedFragments(doc, (node, pos, xml, attr, writtenAt) => {
    if (writtenAt !== undefined && xml !== null) {
      const entries = hiddenMarkers(xml).map((marker) =>
        carriedEntry(marker, writtenAt)
      );
      found.push(...entries);
      hidden.push(...entries);
    } else if (attr !== undefined && xml !== null) {
      const at = attr === "leadingXml" ? pos + 1 : pos + node.nodeSize - 1;
      found.push(
        ...markerFragments(xml).map((fragment) => carriedEntry(fragment, at))
      );
    } else if (isGuardedFragment(node)) {
      found.push({
        signature: preservedSignature(node),
        from: pos,
        to: pos + node.nodeSize,
        node,
        xml,
        end: endOf(node, xml),
      });
    }
  });
  const whole = endsOfWholeRanges(hidden);
  return whole.size === 0 ? found : found.filter((entry) => !whole.has(entry));
}

export interface MarkedRange {
  range: string;
  start: GuardedEntry;
  end: GuardedEntry;
}

/** The bookmarks standing whole among these, each start ahead of its one end */
export function wholeBookmarks(
  entries: readonly GuardedEntry[]
): MarkedRange[] {
  const ends = new Map<string, GuardedEntry[]>();
  for (const entry of entries) {
    if (!entry.end?.bookmark) continue;
    const { range } = entry.end;
    ends.set(range, [...(ends.get(range) ?? []), entry]);
  }
  return [...ends].flatMap(([range, [start, end, ...more]]) =>
    end && more.length === 0 && !start.end?.closes && end.end?.closes
      ? [{ range, start, end }]
      : []
  );
}

/**
 * Whether a change left standing what it may not lose: everything guarded but the bookmarks that
 * are whole, in the order it stood in. A bookmark left in pieces is one thing more to hold.
 */
export function keptWhole(
  was: readonly GuardedEntry[],
  now: readonly GuardedEntry[]
): boolean {
  const held = (entries: readonly GuardedEntry[]) => {
    const whole = new Set(wholeBookmarks(entries).map(({ range }) => range));
    return entries
      .filter(({ end }) => !end || !whole.has(end.range))
      .map(({ signature }) => signature)
      .join("\n");
  };
  return held(was) === held(now);
}
