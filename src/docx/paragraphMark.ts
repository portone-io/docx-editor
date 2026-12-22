/** The run properties of a paragraph mark (`w:pPr/w:rPr`, §17.3.1.29) */

import type { Mark, Node as PMNode } from "prosemirror-model";
import { parseProps, propsChild, renderProps, setChild } from "../ooxml/props";
import { docxSchema } from "../schema";
import { isEmptyRun } from "../schema/emptyRuns";
import { wrapperMarks } from "../schema/wrappers";

/**
 * What a paragraph mark's properties and those of a run do not hand to each other: what records a
 * change made to the mark itself, the width its own characters are fitted to, and what hides it. The
 * editor draws hidden text like any other, so text typed hidden would be missing only once the file
 * is opened in Word.
 */
const OWN_TO_ITS_HOLDER: readonly string[] = [
  "ins",
  "del",
  "moveFrom",
  "moveTo",
  "rPrChange",
  "fitText",
  "vanish",
  "specVanish",
];

/** The `w:rPr` of the run these marks stand in. null for none */
export function runPropsOf(marks: readonly Mark[]): string | null {
  const rPr: unknown = docxSchema.marks.run.isInSet(marks)?.attrs.rPr;
  return typeof rPr === "string" ? rPr : null;
}

/** The `w:rPr` with only what text written elsewhere takes from it. null where nothing is left */
export function sharedRunProps(rPr: string): string | null {
  const props = parseProps(rPr);
  if (props === null) return null;
  const kept = OWN_TO_ITS_HOLDER.filter((name) =>
    propsChild(props.children, name)
  ).reduce((rest, name) => setChild(rest, name, null, "pPr"), props);
  return kept.children.length === 0 ? null : renderProps(kept);
}

/** The `w:rPr` a run takes from the mark of the paragraph with these properties. null for none */
export function markRunProps(pPr: string | null): string | null {
  const props = pPr === null ? null : parseProps(pPr);
  const held = props && propsChild(props.children, "rPr")?.xml;
  return held ? sharedRunProps(held) : null;
}

/**
 * The `w:pPr` with its paragraph mark wearing what this run's `w:rPr` says, null for a plain one. The
 * mark of a new paragraph starts with nothing of its own; one edited where it stands keeps that.
 */
export function withMarkRunProps(
  pPr: string | null,
  rPr: string | null,
  mark: "new" | "edited" = "new"
): string | null {
  const props = parseProps(pPr ?? "<w:pPr/>");
  if (props === null) return pPr;
  const held = propsChild(props.children, "rPr")?.xml ?? null;
  const kept = mark === "edited" && held !== null ? parseProps(held) : null;
  const worn = parseProps((rPr && sharedRunProps(rPr)) ?? "<w:rPr/>");
  if (worn === null) return pPr;
  const written = (kept?.children ?? [])
    .filter(({ name }) => OWN_TO_ITS_HOLDER.includes(name))
    .reduce((rest, { name, xml }) => setChild(rest, name, xml, "pPr"), worn);
  const next = renderProps(written) || null;
  return held === next
    ? pPr
    : renderProps(setChild(props, "rPr", next)) || null;
}

/** The wrappers whose look this node wears rather than one of its own: a link, a placeholder's control */
export function dressingOf(node: PMNode): readonly Mark[] {
  return wrapperMarks(node).filter(
    ({ type, attrs }) =>
      type === docxSchema.marks.link || attrs.showingPlaceholder === true
  );
}

/** The run properties of the first match in the cell with a look of its own. undefined for none */
function firstRunProps(
  cell: PMNode,
  matches: (node: PMNode) => boolean
): string | null | undefined {
  let found: string | null | undefined;
  cell.descendants((node) => {
    if (found !== undefined || node.attrs.showingPlaceholder === true) {
      return false;
    }
    if (matches(node) && dressingOf(node).length === 0) {
      found = runPropsOf(node.marks);
    }
    return true;
  });
  return found;
}

/**
 * The run properties a cell is written in: those of its first text, of its first run waiting to be
 * filled where it holds none, and else of this paragraph's mark.
 */
export function cellRunProps(cell: PMNode, paragraph: PMNode): string | null {
  const text = firstRunProps(cell, (node) => node.isText);
  if (text !== undefined) return text;
  const blank = firstRunProps(cell, isEmptyRun);
  if (blank !== undefined) return blank;
  const pPr: unknown = paragraph.attrs.pPr;
  return markRunProps(typeof pPr === "string" ? pPr : null);
}
