/**
 * The guards over what a document is opened with and the editor only preserves: the fragments a
 * file falls apart without, and the paragraph that ends a section.
 *
 * The first of those is the two ends of a bookmark range, the two ends of a permission or move
 * range, and the pieces of a field, which say what they say only in the order they stand in. A
 * document that lost one of a bookmark's two ends cannot be written back as a file at all
 * (`docx/exportDocx` refuses it). A bookmark may go with the text it was on, whole; the markers an
 * edit sweeps away otherwise are put back (`./keptMarkers`), and nothing puts back the rest. What
 * that guard holds is therefore the list of the nodes it answers for, in the order the document
 * carries them; a section break, which an edit may legitimately move from one paragraph to another,
 * is held by its number instead.
 */

import type { Node as PMNode } from "prosemirror-model";
import { Transform } from "prosemirror-transform";
import { parseProps, propsChild } from "../ooxml/props";
import { type ChangeGuard, rangeHolds, transactionReaches } from "./editGuard";
import { markersSettled, reachesMarkers } from "./keptMarkers";
import { historyReplay } from "./locks";
import { guardedEntries, keptWhole } from "./preservedFragments";

/**
 * A guard that lets a change through only while everything it answers for but the bookmarks reads
 * exactly as it did, which holds number, contents and order at once, and no bookmark is left in
 * pieces, once the range markers the change touched are settled (`./keptMarkers`).
 *
 * It is judged over the change rather than step by step because a marker moved whole is two steps,
 * one taking it out and one putting it back, and neither of them alone leaves the list as it was.
 *
 * Nothing lifts it. A pass is how an edit reaches past a lock the document put on itself, and
 * there is no such thing to reach past here: the file simply has no way to say what a lost marker
 * was. A replay settles nothing, since the history already holds the steps it is made of.
 */
export const preservedGuard: ChangeGuard = {
  name: "preserved",
  change: (tr, state) =>
    tr.getMeta(historyReplay) === true
      ? !reachesMarkers(tr) ||
        keptWhole(guardedEntries(tr.before), guardedEntries(tr.doc))
      : markersSettled(tr, state.selection.empty) !== null,
  shuts: (intent, state) => {
    if (intent.kind !== "replace") return false;
    const { from, to } = intent;
    const deleted = new Transform(state.doc).delete(from, to);
    return markersSettled(deleted, false) === null;
  },
};

/**
 * Whether this paragraph's own properties end a section.
 *
 * `parseProps` counts depth and lists direct children alone, so the `w:sectPr` a `w:pPrChange`
 * carries - the properties the paragraph wore before a tracked change - is not a break this
 * paragraph lays down.
 */
function endsASection(node: PMNode): boolean {
  if (node.type.name !== "paragraph") return false;
  const pPr = node.attrs.pPr;
  if (typeof pPr !== "string") return false;
  const props = parseProps(pPr);
  return props !== null && propsChild(props.children, "sectPr") !== undefined;
}

/** How many paragraphs of this document lay down a section break */
function sectionBreaks(doc: PMNode): number {
  let seen = 0;
  doc.descendants((node) => {
    if (endsASection(node)) seen += 1;
    return true;
  });
  return seen;
}

/**
 * A guard that lets a change through only while it leaves at least as many section breaks standing
 * as it found.
 *
 * A paragraph-level `w:sectPr` is not content: it is where one section of the document ends, and
 * the section carries the page size, the margins and the headers everything up to it is laid out
 * under. Joining that paragraph into the one above it - a Backspace at its start, a selection run
 * across its boundary - would take the whole section away with it, and nothing the editor writes
 * puts a section back.
 *
 * It counts rather than compares, so splitting such a paragraph is still allowed: Enter leaves the
 * break on the half that ends up last (`docx/cloning`), and one break stands where one stood. An
 * edit that adds a break is no business of this guard's either.
 *
 * The count walks the whole document, so it is reached for only once a step has touched a
 * paragraph that lays a break down.
 */
export const sectionGuard: ChangeGuard = {
  name: "section",
  change: (tr) =>
    !transactionReaches(tr, endsASection) ||
    sectionBreaks(tr.doc) >= sectionBreaks(tr.before),
  shuts: (intent, state) => {
    if (intent.kind !== "replace") return false;
    const $from = state.doc.resolve(intent.from);
    const $to = state.doc.resolve(intent.to);
    // Replacing inline content leaves the paragraph and its section properties standing.
    if ($from.parent.type.name === "paragraph" && $from.sameParent($to)) {
      return false;
    }
    return rangeHolds(state.doc, intent.from, intent.to, endsASection);
  },
};
