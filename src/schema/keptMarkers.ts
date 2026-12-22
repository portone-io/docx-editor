/**
 * Settles what becomes of the invisible range markers an edit touches, by what Word does with them
 * (`spec/notes/bookmarks.md`).
 *
 * A marker draws nothing, so an edit is read as one of the text alone. A bookmark whose text went
 * goes with it, whether the edit reached over its ends or stopped beside them, unless it holds a
 * content control the edit leaves standing (`./keptControls`). The other markers it swept away go
 * back in at its edge, since a file that lost one of a pair cannot be written back.
 *
 * Both happen in the very transaction that took the text (`settleMarkers`), never in one appended
 * to it: an appended transaction can be turned down by an application's own `filterTransaction`,
 * which would leave the document with half a pair.
 */

import {
  Fragment,
  Mark,
  type Node as PMNode,
  type ResolvedPos,
} from "prosemirror-model";
import {
  type EditorState,
  TextSelection,
  Transaction,
} from "prosemirror-state";
import {
  AddMarkStep,
  AddNodeMarkStep,
  AttrStep,
  RemoveMarkStep,
  RemoveNodeMarkStep,
  ReplaceAroundStep,
  ReplaceStep,
  type Step,
  Transform,
} from "prosemirror-transform";
import { rangeHolds, transactionReaches } from "./editGuard";
import { docxSchema } from "./index";
import { controlLeft, type Emptying, leftOnControls } from "./keptControls";
import {
  drawsNothing,
  historyReplay,
  insertionInsideLocked,
  replaceShut,
  type StepRange,
} from "./locks";
import {
  type GuardedEntry,
  guardedEntries,
  hidesMarkers,
  isGuardedFragment,
  isRangeMarker,
  keptWhole,
  type MarkedRange,
  wholeBookmarks,
} from "./preservedFragments";
import { isWrapperType, wrappersOf } from "./wrappers";

/** Whether a paragraph shows nothing, whatever range markers it holds */
export function isBlankParagraph(node: PMNode): boolean {
  return (
    node.type === docxSchema.nodes.paragraph &&
    node.children.every(isRangeMarker)
  );
}

/** The same spot in the same block, read as if the block held no range markers */
function besideMarkers($pos: ResolvedPos): ResolvedPos {
  const { parent, parentOffset } = $pos;
  if (!parent.children.some(isRangeMarker)) return $pos;
  let offset = parentOffset;
  parent.forEach((child, at) => {
    if (isRangeMarker(child) && at < parentOffset) offset -= child.nodeSize;
  });
  const shown = parent.children.filter((child) => !isRangeMarker(child));
  return parent.copy(Fragment.fromArray(shown)).resolve(offset);
}

/** Whether a stretch holds nothing, or markers alone, so that selecting it draws a caret */
export function showsAsCaret($from: ResolvedPos, $to: ResolvedPos): boolean {
  return (
    $from.sameParent($to) && besideMarkers($from).pos === besideMarkers($to).pos
  );
}

/** Whether a marker stands in the stretch or right beside it */
export function meetsMarkers($from: ResolvedPos, $to: ResolvedPos): boolean {
  return (
    rangeHolds($from.doc, $from.pos, $to.pos, isRangeMarker) ||
    [$from.nodeBefore, $to.nodeAfter].some((it) => it && isRangeMarker(it))
  );
}

/** The marks written at this spot, which a marker standing beside it says nothing about */
export function marksAt($pos: ResolvedPos): readonly Mark[] {
  return besideMarkers($pos).marks();
}

/**
 * The marks written over this stretch, which are those of the text it holds. A marker wears none
 * of its own, so one opening the stretch would otherwise strip what replaces it of its formatting.
 * null where ProseMirror reads none either, over a stretch opening at the end of its paragraph. One
 * holding markers alone is written at like a caret.
 */
export function marksOver(
  $from: ResolvedPos,
  $to: ResolvedPos
): readonly Mark[] | null {
  return showsAsCaret($from, $to)
    ? marksAt($from)
    : besideMarkers($from).marksAcross(besideMarkers($to));
}

/** How much is shown ahead of a position */
type Shown = (pos: number) => number;

/**
 * Counts what a reader is shown, the end of a paragraph, a row and a cell included.
 * Nothing is shown between two positions with the same count.
 */
export function shownIn(content: Fragment): Shown {
  const seen: (StepRange & { ahead: number })[] = [];
  let total = 0;
  const show = (from: number, to: number) => {
    seen.push({ from, to, ahead: total });
    total += to - from;
  };
  const walk = (inside: Fragment, start: number) => {
    inside.forEach((node, offset) => {
      const pos = start + offset;
      const end = pos + node.nodeSize;
      if (node.isAtom || node.isText) {
        if (!drawsNothing(node)) show(pos, end);
        return;
      }
      walk(node.content, pos + 1);
      const role: unknown = node.type.spec.tableRole;
      if (node.isTextblock || role === "row" || role === "cell") {
        show(end - 1, end);
      }
    });
  };
  walk(content, 0);
  return (pos) => {
    let low = 0;
    let high = seen.length;
    while (low < high) {
      const middle = (low + high) >> 1;
      if (seen[middle].from < pos) low = middle + 1;
      else high = middle;
    }
    if (low === 0) return 0;
    const { from, to, ahead } = seen[low - 1];
    return ahead + Math.min(pos, to) - from;
  };
}

/** A stretch of the document before the change, and whether the change took what it showed */
interface Rewritten extends StepRange {
  taken: boolean;
}

/** Whether the step takes something away and writes nothing: what it puts in is what it closes with */
function deletes(step: Step): boolean {
  if (!(step instanceof ReplaceStep) || step.from === step.to) return false;
  let writes = false;
  step.slice.content.descendants((node) => {
    writes ||= node.isInline;
    return !writes;
  });
  return !writes;
}

/**
 * Whether the step takes what it covers. At a caret, letters written over others take nothing, a
 * syllable being composed and a word being corrected being the same text still, and neither does a
 * paste, which writes over the blank line it lands in.
 */
function takes(tr: Transform, step: Step, atCaret: boolean): boolean {
  return !atCaret || (!pasted(tr) && deletes(step));
}

/** The stretches the change wrote over or took away, those nothing shown stands between read as one */
function rewrittenBy(
  tr: Transform,
  atCaret: boolean,
  shown: Shown
): Rewritten[] {
  const found: Rewritten[] = [];
  const stretches = tr.steps.flatMap((step, index) => {
    if (!(step instanceof ReplaceStep) || step.from === step.to) return [];
    const back = tr.mapping.slice(0, index).invert();
    return {
      from: back.map(step.from, -1),
      to: back.map(step.to, 1),
      taken: takes(tr, step, atCaret),
    };
  });
  for (const next of stretches.sort((a, b) => a.from - b.from)) {
    const last = found.at(-1);
    if (
      last &&
      next.taken === last.taken &&
      shown(next.from) <= shown(last.to)
    ) {
      last.to = Math.max(last.to, next.to);
    } else {
      found.push(next);
    }
  }
  return found;
}

function hasMarkerAttrs(node: PMNode): boolean {
  return (
    hidesMarkers(node) ||
    // The cells a merge from above hides in this row go with it, though the merged cell stands
    (node.type.name === "tableRow" && node.attrs.key !== null) ||
    ((node.type.name === "table" || node.type.name === "tableRow") &&
      typeof node.attrs.leadingXml === "string") ||
    ((node.type.name === "tableCell" || node.type.name === "tableRow") &&
      typeof node.attrs.trailingXml === "string")
  );
}

/** A text edit inside a carrier leaves its XML attributes standing. */
function carrierBoundaryIn(doc: PMNode, from: number, to: number): boolean {
  let found = false;
  doc.nodesBetween(from, to, (node, pos) => {
    if (hasMarkerAttrs(node) && (from <= pos || to >= pos + node.nodeSize)) {
      found = true;
    }
    return !found;
  });
  return found;
}

function markerAttrsReached(tr: Transform): boolean {
  return tr.steps.some((step, index) => {
    const before = tr.docs[index];
    const after = tr.docs[index + 1] ?? tr.doc;
    if (
      step instanceof AttrStep ||
      step instanceof AddNodeMarkStep ||
      step instanceof RemoveNodeMarkStep
    ) {
      const old = before.nodeAt(step.pos);
      const next = after.nodeAt(step.pos);
      return (
        (old !== null && hasMarkerAttrs(old)) ||
        (next !== null && hasMarkerAttrs(next))
      );
    }
    if (step instanceof AddMarkStep || step instanceof RemoveMarkStep)
      return false;
    if (!(step instanceof ReplaceStep || step instanceof ReplaceAroundStep))
      return true;
    let reached = false;
    step.getMap().forEach((oldStart, oldEnd, newStart, newEnd) => {
      reached ||=
        carrierBoundaryIn(before, oldStart, oldEnd) ||
        carrierBoundaryIn(after, newStart, newEnd);
    });
    return reached;
  });
}

/**
 * Whether the change puts in, takes out or rewrites a marker, asked before the whole document is
 * walked: typing mostly does not.
 */
export function reachesMarkers(tr: Transform): boolean {
  return transactionReaches(tr, isGuardedFragment) || markerAttrsReached(tr);
}

/** Whether the change takes text a marker stands beside, or something else that may hide one */
function takesBesideMarkers(tr: Transform, atCaret: boolean): boolean {
  return tr.steps.some((step, index) => {
    if (!(step instanceof ReplaceStep) || step.from === step.to) return false;
    if (!takes(tr, step, atCaret)) return false;
    const { nodeBefore } = tr.docs[index].resolve(step.from);
    const { nodeAfter } = tr.docs[index].resolve(step.to);
    return [nodeBefore, nodeAfter].some(
      (node) => node && (isGuardedFragment(node) || drawsNothing(node))
    );
  });
}

/**
 * Whether a bookmark goes with this stretch: one around text when all of its text does, and an empty
 * one only from inside the stretch, since one at either edge belongs to the text left beside it.
 */
function goesWith(
  shown: Shown,
  bookmark: MarkedRange,
  stretch: StepRange
): boolean {
  const from = shown(stretch.from);
  const to = shown(stretch.to);
  const opens = shown(bookmark.start.to);
  const closes = shown(bookmark.end.from);
  return opens === closes
    ? from < opens && closes < to
    : from <= opens && closes <= to;
}

/** Whether a lock would refuse the stretch had it reached over the bookmark's own ends as well */
function lockedWith(
  before: PMNode,
  { start, end }: MarkedRange,
  { from, to }: StepRange
): boolean {
  return (
    (start.from < from || to < end.to) &&
    replaceShut(before, Math.min(from, start.from), Math.max(to, end.to))
  );
}

/** How often each guarded thing stands in the document, by its signature */
function timesStanding(doc: PMNode): ReadonlyMap<string, number> {
  const times = new Map<string, number>();
  for (const { signature } of guardedEntries(doc)) {
    times.set(signature, (times.get(signature) ?? 0) + 1);
  }
  return times;
}

/**
 * Whether the change took an end of the bookmark away and put it in elsewhere with its text, as a
 * merge of cells does, which is no deletion of that text.
 */
function movedWith(
  tr: Transform,
  { start, end }: MarkedRange,
  standing: ReadonlyMap<string, number>
): boolean {
  const ends = [start, end];
  return (
    ends.every(({ signature }) => standing.get(signature) === 1) &&
    ends.some(({ from }) => tr.mapping.mapResult(from, 1).deleted)
  );
}

/** Which side of what the edit wrote, or of the caret it left, a marker goes back on */
type Side = "before" | "after";

/**
 * The side that leaves what was written over part of a range inside it, and what was written over
 * the text beside a range outside.
 */
function sideOf(
  shown: Shown,
  { to, from, end }: GuardedEntry,
  start: GuardedEntry | undefined,
  stretch: StepRange
): Side {
  const opens = Math.max(start?.to ?? 0, stretch.from);
  const closesText = end?.closes === true && shown(opens) < shown(from);
  return closesText || shown(to) === shown(stretch.to) ? "after" : "before";
}

/**
 * The spot in a paragraph nearest this one. The paragraph after it comes first, as the caret goes
 * there, unless the change wrote something the marker is to close.
 */
function homeNear(
  doc: PMNode,
  wanted: number,
  closing: boolean
): number | null {
  const open = (at: number) => !insertionInsideLocked(doc, at);
  if (doc.resolve(wanted).parent.isTextblock && open(wanted)) return wanted;
  const ahead: number[] = [];
  const behind: number[] = [];
  doc.descendants((node, pos) => {
    if (!node.isTextblock) return true;
    if (pos >= wanted) ahead.push(pos + 1);
    else if (pos + node.nodeSize <= wanted) {
      behind.unshift(pos + node.nodeSize - 1);
    }
    return false;
  });
  const nearest = closing ? [...behind, ...ahead] : [...ahead, ...behind];
  return nearest.find(open) ?? null;
}

/** The marker as it goes back in, inside these controls and the wrappers still standing on its side */
function returning(
  marker: PMNode,
  $at: ResolvedPos,
  side: Side,
  controls: readonly Mark[]
): PMNode {
  const beside = side === "before" ? $at.nodeBefore : $at.nodeAfter;
  return marker.mark(
    marker.marks.filter(
      (mark) =>
        !isWrapperType(mark.type) ||
        controls.includes(mark) ||
        (beside && mark.isInSet(beside.marks))
    )
  );
}

/** Whether the marks at this spot are read off a control or a link that text written there stays out of */
function readsPastEdge($pos: ResolvedPos): boolean {
  const $beside = besideMarkers($pos);
  const read = $beside.nodeBefore ?? $beside.nodeAfter;
  return !!read?.marks.some(
    (mark) => isWrapperType(mark.type) && !mark.isInSet($beside.marks())
  );
}

/**
 * Gives what was written over a stretch opening with a marker the formatting of the text it
 * replaced, where it took the marker's instead. A paste brings its own, and so does what was written
 * at a caret beside a control or a link, whose look is not the text's.
 */
function restyleWritten(tr: Transform, onto: Transform): void {
  tr.steps.forEach((step, index) => {
    if (!(step instanceof ReplaceStep) || step.from === step.to) return;
    const { slice } = step;
    const written = slice.content.firstChild;
    if (!written?.isInline || slice.content.childCount !== 1) return;
    const $from = tr.docs[index].resolve(step.from);
    const $to = tr.docs[index].resolve(step.to);
    if (showsAsCaret($from, $to) && readsPastEdge($from)) return;
    const given = $from.marksAcross($to) ?? Mark.none;
    const meant = marksOver($from, $to) ?? Mark.none;
    if (Mark.sameSet(given, meant) || !Mark.sameSet(given, written.marks)) {
      return;
    }
    const start = tr.mapping.slice(index + 1).map(step.from, 1);
    const from = onto.mapping.map(start, 1);
    const to = onto.mapping.map(start + written.nodeSize, -1);
    onto.removeMark(from, to);
    for (const mark of meant) onto.addMark(from, to, mark);
  });
}

function caretOf(tr: Transform): number | null {
  if (!(tr instanceof Transaction)) return null;
  const { selection } = tr;
  return selection instanceof TextSelection && selection.empty
    ? selection.head
    : null;
}

function pasted(tr: Transform): boolean {
  const event: unknown =
    tr instanceof Transaction ? tr.getMeta("uiEvent") : undefined;
  return event === "paste" || event === "drop";
}

/** The stretch the last step wrote in front of this caret, null where it wrote none there */
function writtenBefore(tr: Transform, caret: number): StepRange | null {
  const start = tr.doc.resolve(caret).start();
  let written: StepRange | null = null;
  tr.mapping.maps.at(-1)?.forEach((_oldStart, _oldEnd, from, to) => {
    if (from <= caret && to >= caret && start < caret) {
      written = { from: Math.max(from, start), to: caret };
    }
  });
  return written;
}

/** The markers going back in at one spot, those on each side of the caret in their order */
type Spot = Record<Side, PMNode[]>;

/** Where every marker the change may not take goes back in, null where one of them has nowhere to */
function spotsFor(
  change: Emptying,
  shown: Shown,
  lost: readonly GuardedEntry[],
  was: readonly GuardedEntry[],
  stretches: readonly StepRange[],
  onControls: ReadonlySet<string>
): Map<number, Spot> | null {
  const { tr } = change;
  const spots = new Map<number, Spot>();
  const starts = new Map(
    was.flatMap((entry): [string, GuardedEntry][] =>
      entry.end && !entry.end.closes ? [[entry.end.range, entry]] : []
    )
  );
  // The start of the text already closed behind, which the markers after it stay behind as well
  let behind = -1;
  for (const entry of lost) {
    const { node, from, to, end } = entry;
    if (node === null || !isRangeMarker(node)) return null;
    // A marker is not put back into a control yet, but for one of a bookmark on a control inside it
    const controls = wrappersOf(node, docxSchema.marks.sdt);
    if (controls.length > 0 && !onControls.has(end?.range ?? "")) return null;
    const stretch = stretches.find((it) => it.from <= from && it.to >= to) ?? {
      from,
      to,
    };
    const side =
      behind === stretch.from
        ? "after"
        : sideOf(shown, entry, starts.get(end?.range ?? ""), stretch);
    if (side === "after") behind = stretch.from;
    const opens = tr.mapping.map(stretch.from, -1);
    const closes = tr.mapping.map(stretch.to, 1);
    const at =
      side === "before"
        ? homeNear(tr.doc, opens, false)
        : homeNear(tr.doc, closes, opens < closes);
    if (at === null) return null;
    const spot = spots.get(at) ?? { before: [], after: [] };
    const left = controls.filter((control) =>
      controlLeft(change, control, entry)
    );
    const back = returning(node, tr.doc.resolve(at), side, left);
    if (!controls.every((control) => control.isInSet(back.marks))) return null;
    spot[side].push(back);
    spots.set(at, spot);
  }
  return spots;
}

interface Settlement {
  /** The steps to add to the change */
  steps: readonly Step[];
  /** Where the caret the change left stands after them */
  caret: number | null;
}

/**
 * What takes away the bookmarks whose text went and puts back the other markers swept away with it,
 * null where the document cannot be left holding everything it is guarded for.
 *
 * A deletion of nothing but markers is one of those: with them back it would do nothing, and a
 * command may not report that it did something then (`lockHonesty`).
 */
export function markersSettled(
  tr: Transform,
  atCaret: boolean
): Settlement | null {
  const caret = caretOf(tr);
  const { before } = tr;
  if (!reachesMarkers(tr) && !takesBesideMarkers(tr, atCaret)) {
    return { steps: [], caret };
  }
  const was = guardedEntries(before);
  const shown = shownIn(before.content);
  const stretches = rewrittenBy(tr, atCaret, shown);
  const standing = timesStanding(tr.doc);
  const emptied = wholeBookmarks(was).filter(
    (bookmark) =>
      stretches.some(
        (stretch) =>
          stretch.taken &&
          goesWith(shown, bookmark, stretch) &&
          !lockedWith(before, bookmark, stretch)
      ) && !movedWith(tr, bookmark, standing)
  );
  const change: Emptying = { tr, bookmarks: emptied, landing: tr.doc };
  const onControls = leftOnControls(change);
  const going = new Set(
    emptied.map(({ range }) => range).filter((range) => !onControls.has(range))
  );
  const goes = ({ end }: GuardedEntry) => end !== null && going.has(end.range);
  const spots = spotsFor(
    change,
    shown,
    was.filter((it) => !goes(it) && !standing.has(it.signature)),
    was,
    stretches,
    onControls
  );
  if (spots === null) return null;

  const onto = new Transform(tr.doc);
  for (const { from, to } of was.filter(goes)) {
    const left = tr.mapping.mapResult(from, 1);
    if (left.deleted) continue;
    const at = onto.mapping.map(left.pos);
    onto.delete(at, at + to - from);
  }
  for (const [at, { before: ahead, after }] of spots) {
    if (at !== caret) onto.insert(onto.mapping.map(at), [...ahead, ...after]);
  }
  if (!pasted(tr)) restyleWritten(tr, onto);

  // The history takes the next letter as part of this edit only where the last step stands beside
  // it, so the markers at the caret go in last, or what was written there is written over itself
  let left = caret === null ? null : onto.mapping.map(caret);
  if (caret !== null && left !== null) {
    const own = spots.get(caret);
    const written = writtenBefore(tr, caret);
    if (own) {
      onto.insert(left, [...own.before, ...own.after]);
      left += Fragment.from(own.before).size;
    } else if (written && onto.steps.length > 0) {
      const from = onto.mapping.map(written.from);
      onto.replace(from, left, onto.doc.slice(from, left));
    }
  }
  if (tr.steps.every(deletes) && onto.doc.eq(before)) return null;
  return keptWhole(was, guardedEntries(onto.doc))
    ? { steps: onto.steps, caret: left }
    : null;
}

/** The stretch a deletion took: the selection, or what stood right beside the caret */
function takenAtCaret(
  tr: Transaction,
  { doc, selection }: EditorState
): { $from: ResolvedPos; $to: ResolvedPos } | null {
  if (!(selection instanceof TextSelection) || !tr.selection.empty) return null;
  if (!tr.docChanged || !tr.steps.every(deletes)) return null;
  if (!selection.empty) return selection;
  const [step] = tr.steps;
  return tr.steps.length === 1 &&
    step instanceof ReplaceStep &&
    (step.from === selection.head || step.to === selection.head)
    ? { $from: doc.resolve(step.from), $to: doc.resolve(step.to) }
    : null;
}

/**
 * The marks the caret goes on writing with after a deletion, which ProseMirror reads off a marker
 * opening the stretch, and compares with those of a marker standing before the caret.
 */
function storedAfter(
  tr: Transaction,
  state: EditorState
): readonly Mark[] | null {
  const taken = takenAtCaret(tr, state);
  if (taken === null) return tr.storedMarks;
  const { $from, $to } = taken;
  if (!meetsMarkers($from, $to) || showsAsCaret($from, $to)) {
    return tr.storedMarks;
  }
  const given = $from.marksAcross($to) ?? Mark.none;
  if (tr.storedMarks !== null && !Mark.sameSet(tr.storedMarks, given)) {
    return tr.storedMarks;
  }
  const meant = marksOver($from, $to);
  if (meant === null) return null;
  const own = marksAt(tr.selection.$from);
  return Mark.sameSet(own, meant) ? null : meant;
}

/**
 * Adds to a transaction the guards let through the steps that settle the markers it touched.
 *
 * The caret stays where the text went, which is inside a range that held only part of it. A replay
 * already holds the steps that settled the edit it replays.
 */
export function settleMarkers(tr: Transaction, state: EditorState): void {
  if (tr.getMeta(historyReplay) === true) return;
  const { steps, caret } = markersSettled(tr, state.selection.empty) ?? {
    steps: [],
    caret: null,
  };
  const stored = storedAfter(tr, state);
  for (const step of steps) tr.step(step);
  if (steps.length > 0 && caret !== null) {
    tr.setSelection(TextSelection.create(tr.doc, caret));
  }
  if (stored !== tr.storedMarks) tr.setStoredMarks(stored);
}
