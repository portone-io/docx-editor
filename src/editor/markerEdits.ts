/**
 * Makes the keys, the clipboard and a drag treat text holding invisible range markers as the same
 * text without them (`schema/keptMarkers`).
 *
 * ProseMirror takes the shape of an edit from where the selection stands in its paragraphs: a
 * deletion running from the start of one to the start of another takes the first away whole, and
 * Backspace joins only from the very start. A marker standing between the caret and that edge
 * hides it, so the line left behind would take the wrong alignment and the key would do nothing.
 * The markers in the way are therefore taken out ahead of the edit, in the one transaction, and
 * the guards put them back with it.
 */

import {
  Fragment,
  Mark,
  type ResolvedPos,
  type Slice,
} from "prosemirror-model";
import {
  type Command,
  EditorState,
  type Selection,
  TextSelection,
  type Transaction,
} from "prosemirror-state";
import { Transform } from "prosemirror-transform";
import { rangeHolds } from "../schema/editGuard";
import { isBlankParagraph, marksAt, marksOver } from "../schema/keptMarkers";
import { drawsNothing, replaceShut, type StepRange } from "../schema/locks";
import { isRangeMarker } from "../schema/preservedFragments";
import { marksWrittenOver } from "./formatSource";
import { type Direction, reachBeyond } from "./inlineControlEdits";

/** The markers standing in a row beside this spot, a stretch of no length where none does */
function markersBeside($pos: ResolvedPos, dir: Direction): StepRange {
  let at = $pos.pos;
  for (;;) {
    const $at = $pos.doc.resolve(at);
    const next = dir < 0 ? $at.nodeBefore : $at.nodeAfter;
    if (!next || !isRangeMarker(next)) break;
    at += dir * next.nodeSize;
  }
  return dir < 0 ? { from: at, to: $pos.pos } : { from: $pos.pos, to: at };
}

/** Whether the spot stands at this edge of its paragraph, or would with no marker in between */
function reachesEdge($pos: ResolvedPos, dir: Direction): boolean {
  if (!$pos.parent.isTextblock) return false;
  const beside = markersBeside($pos, dir);
  return dir < 0 ? beside.from === $pos.start() : beside.to === $pos.end();
}

/** What stands undrawn in a row beside this spot, up to the first thing a lock shuts */
function undrawnBeside($pos: ResolvedPos, dir: Direction): Fragment {
  const { doc, pos } = $pos;
  let found = Fragment.empty;
  for (let at = pos; ; ) {
    const $at = doc.resolve(at);
    const next = dir < 0 ? $at.nodeBefore : $at.nodeAfter;
    if (!next || !drawsNothing(next)) return found;
    const beyond = at + dir * next.nodeSize;
    if (replaceShut(doc, Math.min(at, beyond), Math.max(at, beyond))) {
      return found;
    }
    const one = Fragment.from(next);
    found = dir < 0 ? one.append(found) : found.append(one);
    at = beyond;
  }
}

/**
 * The slice a cut, a copy or a drag of the selection takes, with the markers standing beside the
 * selection in it: a bookmark moves with its text whether or not the selection reached its ends.
 * A comment's marks standing between them stay in the document, so they are not taken along.
 */
export function sliceWithMarkers(state: EditorState, slice: Slice): Slice {
  const { selection, doc } = state;
  if (!(selection instanceof TextSelection) || selection.empty) return slice;
  const { $from, $to, from, to } = selection;
  const markers = (beside: Fragment) =>
    Fragment.from(beside.content.filter(isRangeMarker));
  const before = undrawnBeside($from, -1);
  const after = undrawnBeside($to, 1);
  const ahead = markers(before);
  const behind = markers(after);
  if (ahead.size + behind.size === 0 || !slice.eq(selection.content())) {
    return slice;
  }
  const start = from - before.size;
  const alone = new Transform(doc)
    .replaceWith(to, to + after.size, behind)
    .replaceWith(start, from, ahead).doc;
  return alone.slice(start, start + ahead.size + to - from + behind.size, true);
}

/** The markers keeping the spot from this edge of its paragraph, where nothing else does */
function markersToEdge($pos: ResolvedPos, dir: Direction): StepRange[] {
  const beside = markersBeside($pos, dir);
  return beside.from < beside.to && reachesEdge($pos, dir) ? [beside] : [];
}

/** The markers hiding an edge of a paragraph from either end of the selection */
function markersHidingEdges({ $from, $to }: Selection): StepRange[] {
  return [
    ...markersToEdge($from, -1),
    ...($from.pos === $to.pos ? [] : markersToEdge($to, -1)),
    ...markersToEdge($to, 1),
  ];
}

/** A transaction opening with these markers taken out, for the guards to put back at its end */
function without(state: EditorState, markers: readonly StepRange[]) {
  const { tr } = state;
  for (const { from, to } of markers) {
    const start = tr.mapping.map(from);
    const end = tr.mapping.map(to);
    if (start < end) tr.delete(start, end);
  }
  return tr;
}

/** The selection deleted as it would be with no marker at the edges it reaches */
export function deletedSelection(state: EditorState): Transaction {
  return without(state, markersHidingEdges(state.selection)).deleteSelection();
}

export const deleteSelectedText: Command = (state, dispatch) => {
  if (state.selection.empty) return false;
  dispatch?.(deletedSelection(state).scrollIntoView());
  return true;
};

/**
 * The selection with its ends carried over the markers hiding an edge from them, for the edits
 * ProseMirror builds itself. null where it already reaches as far.
 */
export function selectionToEdges(state: EditorState): TextSelection | null {
  const { selection } = state;
  if (!(selection instanceof TextSelection) || selection.empty) return null;
  const { $from, $to } = selection;
  const from = markersToEdge($from, -1)[0]?.from ?? $from.pos;
  const to = reachesEdge($to, -1)
    ? $to.start()
    : (markersToEdge($to, 1)[0]?.to ?? $to.pos);
  if (to <= from || (from === $from.pos && to === $to.pos)) return null;
  const backwards = selection.head < selection.anchor;
  return TextSelection.create(
    state.doc,
    backwards ? to : from,
    backwards ? from : to
  );
}

/** What stands between a key and what it reaches for, whichever of the two paragraphs holds it */
function markersInTheWay($cursor: ResolvedPos, dir: Direction): StepRange[] {
  const beside = markersBeside($cursor, dir);
  const inTheWay = beside.from < beside.to ? [beside] : [];
  if (!reachesEdge($cursor, dir)) return inTheWay;
  // A paragraph showing nothing goes whole rather than being joined, so it has to read as empty
  if (isBlankParagraph($cursor.parent)) {
    inTheWay.push(...markersToEdge($cursor, dir < 0 ? 1 : -1));
  }
  const edge = dir < 0 ? $cursor.before() : $cursor.after();
  const $edge = $cursor.doc.resolve(edge);
  const neighbour = dir < 0 ? $edge.nodeBefore : $edge.nodeAfter;
  if (neighbour?.childCount && isBlankParagraph(neighbour)) {
    const from = dir < 0 ? edge - neighbour.nodeSize + 1 : edge + 1;
    inTheWay.push({ from, to: from + neighbour.content.size });
  }
  return inTheWay;
}

/**
 * The spot the key reaches out from, null for a selection the key deletes. One holding markers
 * alone shows as a caret, so it is read as one standing at its far end, past all it holds.
 */
function caretOf({ $from, $to }: Selection, dir: Direction) {
  const $caret = dir < 0 ? $to : $from;
  const { from, to } = markersBeside($caret, dir);
  return from <= $from.pos && to >= $to.pos ? $caret : null;
}

/**
 * Backspace and Delete beside range markers: the key does what `reachOut` does from the edge of a
 * paragraph the markers hide, and takes the character beyond them anywhere else.
 */
export function deletePastMarkers(dir: Direction, reachOut: Command): Command {
  return (state, dispatch) => {
    const { selection } = state;
    if (!(selection instanceof TextSelection)) return false;
    const $caret = caretOf(selection, dir);
    if ($caret === null) {
      return markersHidingEdges(selection).length > 0
        ? deleteSelectedText(state, dispatch)
        : false;
    }
    const inTheWay = markersInTheWay($caret, dir);
    if (inTheWay.length === 0) return false;

    const tr = without(state, inTheWay);
    // The commands read the document alone, so it is put to them as it stands with nothing hidden
    const plain = EditorState.create({ doc: tr.doc, selection: tr.selection });
    let built: Transaction | null = null;
    const handled = reachOut(plain, (reached) => {
      built = joined(state, tr, reached);
    });
    if (handled) {
      if (built !== null) dispatch?.(built);
      return true;
    }
    const { from, to } = markersBeside($caret, dir);
    const reach = reachBeyond(state.doc, dir < 0 ? from : to, dir);
    // With nothing beyond them the key is still taken: the browser would reach for the markers
    if (reach === null) return true;
    const $start = state.doc.resolve(reach.from);
    const marks = marksOver($start, state.doc.resolve(reach.to)) ?? Mark.none;
    const taken = state.tr.delete(reach.from, reach.to);
    // Where the text went, so that the next goes back between the ends of a range that held it
    taken.setSelection(TextSelection.create(taken.doc, reach.from));
    if (!Mark.sameSet(marksAt(taken.selection.$from), marks)) {
      taken.setStoredMarks(marks);
    }
    dispatch?.(taken.scrollIntoView());
    return true;
  };
}

/** The command where a selection stands, or a caret nothing visible divides from its paragraph's edge */
export function atHiddenEdge(dir: Direction, command: Command): Command {
  return (state, dispatch, view) =>
    (!state.selection.empty || reachesEdge(state.selection.$from, dir)) &&
    command(state, dispatch, view);
}

/** What a command built over the document without the markers, carried onto the one holding them */
function joined(
  state: EditorState,
  tr: Transaction,
  reached: Transaction
): Transaction {
  const selection = reached.selection.getBookmark();
  if (!reached.docChanged) {
    const back = tr.mapping.invert();
    return state.tr
      .setSelection(selection.map(back).resolve(state.doc))
      .scrollIntoView();
  }
  for (const step of reached.steps) tr.step(step);
  tr.setSelection(selection.resolve(tr.doc));
  if (reached.storedMarks !== null) tr.setStoredMarks(reached.storedMarks);
  return tr.scrollIntoView();
}

/**
 * A paste put in as it would be with no marker in the way, null where none is. `plain` is a paste
 * asked to take the formatting of what stands there, which ProseMirror would read off a marker.
 */
export function pastedPastMarkers(
  state: EditorState,
  slice: Slice,
  plain: boolean
): Transaction | null {
  const { selection } = state;
  if (!(selection instanceof TextSelection)) return null;
  const { $from, $to } = selection;
  const alone =
    slice.openStart === 0 &&
    slice.openEnd === 0 &&
    slice.content.childCount === 1
      ? slice.content.firstChild
      : null;
  // What goes in among the words of a paragraph takes no shape from its edges
  if (alone?.isInline) {
    if (!plain || !rangeHolds(state.doc, $from.pos, $to.pos, isRangeMarker)) {
      return null;
    }
    const marks =
      state.storedMarks ?? marksWrittenOver(state, selection) ?? Mark.none;
    return state.tr.replaceSelectionWith(alone.mark(marks), false);
  }
  const hiding = markersHidingEdges(selection);
  if (hiding.length === 0) return null;
  const tr = without(state, hiding);
  return alone
    ? tr.replaceSelectionWith(alone, false)
    : tr.replaceSelection(slice);
}
