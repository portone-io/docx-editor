/**
 * Evaluates OOXML content and deletion locks for inline controls, for the containers a control
 * stands around whole - a table cell, a block-level control - and for a control holding nothing,
 * whose extent is the node it stands as, between blocks or inside a paragraph.
 *
 * `lockGuard` is what `./guards` registers all of this as, and it is the only way in: a caller
 * asking about a lock asks the one guard list, which asks the locks along with every other rule an
 * edit is judged by. What a lock says about a whole document or a whole selection - a question
 * about the document rather than about an edit - is exported beside it.
 */

import type {
  Fragment,
  Mark,
  Node as PMNode,
  ResolvedPos,
} from "prosemirror-model";
import { PluginKey, type Selection } from "prosemirror-state";
import {
  AddMarkStep,
  AddNodeMarkStep,
  AttrStep,
  RemoveMarkStep,
  RemoveNodeMarkStep,
  ReplaceAroundStep,
  ReplaceStep,
  type Step,
} from "prosemirror-transform";
import {
  controlAttrsOf,
  controlFactsOf,
  isEmptyInlineControl,
} from "./controlAttrs";
import type { EditIntent, StepGuard } from "./editGuard";
import { docxSchema } from "./index";
import { isRangeMarker } from "./preservedFragments";
import { wrappersOf } from "./wrappers";

/**
 * The pass that lets a transaction through the guard, which is how a lock can be lifted at all.
 * A plugin key is used as the name so that it cannot collide with a consumer's own metadata.
 */
export const unlockAllowed = new PluginKey<boolean>("docxEditorUnlockAllowed");

/**
 * The pass an undo or a redo carries (`editor/commands/historyCommands`).
 *
 * Every step the history replays is the reverse of a step that passed the guard when it was made,
 * so replaying one leads back to a state that was allowed and nothing else. Without the pass the
 * reverse of a lock - a step across the very stretch that lock shut - would be refused, and the
 * refusal would take the whole history behind it down as well.
 */
export const historyReplay = new PluginKey<boolean>("docxEditorHistoryReplay");

/**
 * The pass the one transaction that settles a control carries
 * (`editor/plugins/controlLifecycle`).
 *
 * A `w:temporary` control is removed when its contents are edited (§17.5.2.43) and a
 * `w:showingPlcHdr` one stops claiming to hold placeholder text, neither of which a user asks for
 * and neither of which a lock or a control's edge would let through. The transaction carrying this
 * holds nothing but those two writes, and what a lock does say about them - that a control locked
 * against deletion keeps its wrapper - is settled there rather than by a refusal here
 * (`spec/notes/contentControls.md`).
 */
export const controlLifted = new PluginKey<boolean>("docxEditorControlLifted");

/**
 * The pass the transaction that keeps an inline control through an edit of its contents carries
 * (`editor/plugins/controlContents`).
 *
 * Writing over everything a control holds is an edit of its contents rather than its deletion
 * (`controlsWrittenInto`), and that transaction is what keeps the control standing: it lays the
 * control back over what was written, or leaves the control standing as one holding nothing. Only
 * the deletion made before a composition opens leaves it standing itself. When the caret then
 * writes into a control it emptied, the node it stood as goes, since the control stands as the new
 * text instead. That removal is the one step here a lock against deletion would refuse, and it
 * removes no control.
 *
 * The same transaction takes away a run holding no characters that text written beside it filled
 * (`editor/formatSource`), giving that text the run's formatting and laying the controls the run
 * stood in over it first, so a control a lock keeps never stands on nothing.
 */
export const controlKept = new PluginKey<boolean>("docxEditorControlKept");

/** What one control states about editing and deleting it, as the schema records it */
interface Locks {
  /** Whether its `w:lock` says the contents may not be edited */
  contents: boolean;
  /** Whether its `w:lock` says it may not be deleted, not even whole */
  deletion: boolean;
  /** Whether it is a `w:group`, which shuts its contents on terms of its own */
  group: boolean;
}

const OPEN: Locks = { contents: false, deletion: false, group: false };

/**
 * Whether this control shuts what stands inside it, where `inner` says whether another control
 * stands between that spot and this one: a `w:group` is superseded by one and a `w:lock` is not
 * (`spec/notes/contentControls.md`).
 */
function shutsContents(locks: Locks, inner: boolean): boolean {
  return locks.contents || (locks.group && !inner);
}

/** Whether this control shuts its contents with nothing inside it to supersede that */
function shutsAlone(locks: Locks): boolean {
  return shutsContents(locks, false);
}

/** The stretch a judgement or an edit runs over */
export interface StepRange {
  from: number;
  to: number;
}

/**
 * Every content control this inline node sits inside, locked or open, outermost first. Empty when
 * it sits in none.
 *
 * A control may hold a control (`schema/wrappers`), and each of them locks on its own terms.
 */
function sdtMarksOf(node: PMNode | null | undefined): readonly Mark[] {
  return node ? wrappersOf(node, docxSchema.marks.sdt) : [];
}

/** What the control this mark stands for states (`schema`) */
function markLocks(mark: Mark): Locks {
  return {
    contents: mark.attrs.contentsLocked === true,
    deletion: mark.attrs.deletionLocked === true,
    group: mark.attrs.group === true,
  };
}

/**
 * The control shutting the contents this inline node is part of. Null when it sits in no control,
 * or in none that shuts, a control locked against deletion alone included.
 *
 * This is about the node rather than about a spot inside it, so nothing here supersedes a group.
 */
export function lockedMarkOf(node: PMNode | null | undefined): Mark | null {
  return sdtMarksOf(node).find((mark) => shutsAlone(markLocks(mark))) ?? null;
}

/**
 * Every control a spot stands inside, outermost first.
 *
 * Only a spot with the very same control on both sides is inside it. At either edge the other side
 * belongs to a different control or to none, and since the mark is not inclusive what goes in
 * there falls outside the control.
 */
function controlsAcross($pos: ResolvedPos): readonly Mark[] {
  const after = sdtMarksOf($pos.nodeAfter);
  return sdtMarksOf($pos.nodeBefore).filter((mark) =>
    after.some((other) => other.eq(mark))
  );
}

/** Whether any of the controls a spot stands inside shuts it, the innermost one standing last */
function marksShut(marks: readonly Mark[]): boolean {
  return marks.some((mark, index) =>
    shutsContents(markLocks(mark), index < marks.length - 1)
  );
}

/** What the control this container stands for states. Nothing at all for anything else */
function containerLocks(node: PMNode | null | undefined): Locks {
  const names = controlAttrsOf(node);
  if (!node || !names) return OPEN;
  const facts = controlFactsOf(names, node.attrs);
  return {
    contents: facts.contentsLocked,
    deletion: facts.deletionLocked,
    group: facts.group,
  };
}

/** Whether the control this container stands for shuts its contents (`schema`) */
export function isLockedContainer(node: PMNode | null | undefined): boolean {
  return shutsAlone(containerLocks(node));
}

/** Whether these locks state either clause, which is what a lock in the document is */
function statesLock(locks: Locks): boolean {
  return locks.contents || locks.deletion;
}

/**
 * Whether this node carries a lock of either clause, an inline one wearing a control's mark and a
 * carrier standing for one alike.
 * This is the question about the document holding a lock at all rather than about editing a spot,
 * so a control locked against deletion alone counts (`editor/commands/lockCommands`). A `w:group`
 * is not a lock and does not: it shuts its contents, and there is nothing in it to lift.
 *
 * Both are asked of every node rather than one or the other: a control holding nothing states its
 * own lock in its attributes and wears the marks of the wrappers around it at the same time
 * (`docx/wrappers`), so reading only the marks would miss the lock it states itself.
 */
export function carriesLock(node: PMNode): boolean {
  if (statesLock(containerLocks(node))) return true;
  return sdtMarksOf(node).some((mark) => statesLock(markLocks(mark)));
}

/** A textblock a judgement or an edit runs through, and where its content begins */
export interface Textblock {
  node: PMNode;
  start: number;
}

/** One content control inside a textblock, as the one whole stretch it covers */
export interface ControlSpan extends StepRange {
  mark: Mark;
}

/**
 * Every control in this textblock, locked or open, each as the one whole stretch it covers.
 *
 * A control that wrapped several runs comes in as several inlines wearing the very same mark, and
 * what a lock answers for is the control rather than the run: a stretch covering one run of a
 * control whole still covers only a part of the control.
 *
 * A control standing inside another gives a span of its own, the outer one first, and the two
 * overlap: each locks on its own terms.
 */
export function controlSpans(block: Textblock): ControlSpan[] {
  const spans: ControlSpan[] = [];
  // The controls the node before this one stood in, so that a control reaching on is extended
  // rather than started again. Two controls never wear the same mark, so equality is the match
  let reaching: ControlSpan[] = [];
  block.node.forEach((child, offset) => {
    const from = block.start + offset;
    const to = from + child.nodeSize;
    const standing: ControlSpan[] = [];
    for (const mark of sdtMarksOf(child)) {
      const carried = reaching.find(
        (span) => span.to === from && span.mark.eq(mark)
      );
      if (carried) {
        carried.to = to;
        standing.push(carried);
        continue;
      }
      const started: ControlSpan = { from, to, mark };
      spans.push(started);
      standing.push(started);
    }
    reaching = standing;
  });
  return spans;
}

/**
 * What the container shutting this position holds, as the stretch a step has to reach to change
 * it. Null where no container around the position shuts it.
 *
 * `inner` says whether a control already stands between the position and the containers around it.
 * The walk runs outward and remembers every container it passes, since a container that does not
 * shut is still a control standing inside the next one out.
 */
function lockedContainerContent(
  $pos: ResolvedPos,
  inner: boolean
): StepRange | null {
  let passed = inner;
  for (let depth = $pos.depth; depth > 0; depth -= 1) {
    const node = $pos.node(depth);
    if (controlAttrsOf(node) === null) continue;
    if (shutsContents(containerLocks(node), passed)) {
      const from = $pos.before(depth) + 1;
      return { from, to: from + node.content.size };
    }
    passed = true;
  }
  return null;
}

/** The same, for a spot whose own controls - the inline marks it stands inside - count as well */
function lockedContentAt(doc: PMNode, pos: number): StepRange | null {
  const $pos = doc.resolve(pos);
  return lockedContainerContent($pos, controlsAcross($pos).length > 0);
}

/**
 * Whether what stands at this position sits inside a container a control shuts.
 *
 * This is what the block intent is answered by, which is how a paragraph edit leaves its locked
 * paragraphs out (`editor/paragraphEdits`), and it is deliberately not `rangeTouchesLocked` over
 * the paragraph: a paragraph merely holding a locked control keeps its own alignment and indent.
 * An inline control the paragraph holds stands inside the paragraph rather than around it, so it
 * supersedes nothing here.
 */
function insideLockedContainer(doc: PMNode, pos: number): boolean {
  return lockedContainerContent(doc.resolve(pos), false) !== null;
}

/**
 * Whether this stretch reaches what a locked container holds.
 *
 * A stretch that only runs up to where the content begins or ends leaves that content alone: that
 * is the shape of a change to the container itself rather than to its contents, which is how a
 * column is given a new width. A stretch of no length at all, an insertion, is inside as soon as
 * it stands within the content.
 * A stretch covering the whole container reaches none of this, since it stands outside the content
 * on both sides: taking the container away whole is the deletion clause's question instead.
 */
function reachesLockedContainer(doc: PMNode, range: StepRange): boolean {
  const content =
    lockedContentAt(doc, range.from) ?? lockedContentAt(doc, range.to);
  if (!content) return false;
  if (range.from === range.to) return true;
  return range.from < content.to && range.to > content.from;
}

/** The stretch a step rewrites, and what it does to what stands there */
interface EditedRange extends StepRange {
  /**
   * Whether the step takes what stands in the stretch away, as against marking it where it
   * stands. Only a step that takes content away can be a control being deleted; a mark laid
   * across a whole control leaves the control standing, so it is an edit of its contents.
   */
  takesAway: boolean;
}

/**
 * Whether the stretch covers this control from end to end, which is the control going whole.
 *
 * This is also what reaches a control that draws nothing, since it holds no spot a caret could
 * stand in: a selection merely resting at its edge points at no control the user can see
 * (`editor/commands/lockCommands`).
 */
export function coversWhole(range: StepRange, span: StepRange): boolean {
  return range.from <= span.from && range.to >= span.to;
}

function overlaps(range: StepRange, span: StepRange): boolean {
  return range.from < span.to && range.to > span.from;
}

/**
 * Whether this node puts nothing on the page: a control holding nothing, a comment's marker, a run
 * holding no characters, or a preserved element drawn as nothing, such as a bookmark.
 *
 * A run holding no characters counts even where its highlight is drawn, since it holds no text.
 */
export function drawsNothing(node: PMNode): boolean {
  switch (node.type.name) {
    case "commentStart":
    case "commentEnd":
    case "commentReference":
    case "emptyRun":
      return true;
    case "rawBlock":
    case "rawInline":
    case "rawRunContent":
      return node.attrs.display === "hidden";
    default:
      return isEmptyInlineControl(node);
  }
}

/**
 * The stretch with whatever draws nothing at either end of it, outside the control, set aside.
 *
 * A drag carried past the end of the line, a Shift-click there and a triple click all take in
 * whatever stands between the control and the end of its paragraph, and a paragraph written by a
 * word processor often holds an empty run or a bookmark there. None of it is on screen, so a
 * selection holding it still shows the user the control's text and nothing else.
 */
function visibleStretch(
  block: Textblock,
  range: StepRange,
  span: StepRange
): StepRange {
  let { from, to } = range;
  const children: { node: PMNode; at: number }[] = [];
  block.node.forEach((node, offset) => {
    children.push({ node, at: block.start + offset });
  });
  for (const { node, at } of children) {
    if (at === from && from < span.from && drawsNothing(node)) {
      from = at + node.nodeSize;
    }
  }
  for (const { node, at } of children.reverse()) {
    if (at + node.nodeSize === to && to > span.to && drawsNothing(node)) {
      to = at;
    }
  }
  return { from, to };
}

/**
 * Whether this stretch stands inside the control, reaching one of its edges or both at most.
 *
 * An inline control is a mark, so no position stands between its edge and the text beside it, and
 * a selection of everything it holds is the same stretch as a selection of the control. The
 * stretch is read as what the control holds, since replacing the contents is an edit the
 * specification keeps apart from removing the control (`spec/notes/contentControls.md`): the new
 * text goes into the control. A stretch reaching visible content outside the control holds the
 * control itself.
 */
function standsWithin(
  block: Textblock,
  range: StepRange,
  span: StepRange
): boolean {
  if (range.from >= range.to) return false;
  const end = block.start + block.node.content.size;
  if (range.from < block.start || range.to > end) return false;
  const visible = visibleStretch(block, range, span);
  return visible.from >= span.from && visible.to <= span.to;
}

/**
 * Whether one control refuses this step, which is the two-question judgement.
 *
 * Covering the control whole and taking it away is the control being deleted as one, and the
 * deletion clause is the whole of the answer: the contents going with it is what a deletion is.
 * Anything else - a partial overlap, a mark laid over the control, or an insertion, which has no
 * length and so covers nothing whole - reaches into the contents, and the contents clause answers.
 *
 * A stretch covering the control from edge to edge and nothing visible besides is its contents
 * where the lock lets them be edited, and the control is kept (`controlKept`). Where the lock shuts
 * them, the same stretch is the control itself: the editor draws no edge a selection could take
 * the control by, so this is the one selection that can.
 */
function shuts(
  locks: Locks,
  range: EditedRange,
  span: StepRange,
  inner: boolean,
  within: boolean
): boolean {
  const open = !shutsContents(locks, inner);
  return range.takesAway && coversWhole(range, span) && !(within && open)
    ? locks.deletion
    : !open && overlaps(range, span);
}

/** Whether one control of this textblock refuses the step */
function spanShut(
  block: Textblock,
  spans: readonly ControlSpan[],
  span: ControlSpan,
  range: EditedRange
): boolean {
  return shuts(
    markLocks(span.mark),
    range,
    span,
    supersededSpan(spans, span, range),
    standsWithin(block, range, span)
  );
}

/**
 * The inline controls replacing this stretch writes into rather than takes away, each as the
 * whole stretch it covers, outermost first.
 *
 * These are the controls the stretch stands within (`standsWithin`) whose contents no lock of
 * their own shuts, which is what the lock guard reads as an edit of the contents rather than a
 * deletion. What takes the stretch's place belongs inside each of them, and a control the
 * replacement leaves holding nothing still stands (`editor/plugins/controlContents`). A stretch
 * of range markers alone draws as a caret beside the control, and is written at like one.
 */
export function controlsWrittenInto(
  doc: PMNode,
  from: number,
  to: number
): ControlSpan[] {
  if (from >= to) return [];
  const $from = doc.resolve(from);
  if (!$from.parent.isTextblock || !$from.sameParent(doc.resolve(to))) {
    return [];
  }
  const block: Textblock = { node: $from.parent, start: $from.start() };
  if (doc.slice(from, to).content.content.every(isRangeMarker)) return [];
  const range: StepRange = { from, to };
  const spans = controlSpans(block);
  return spans.filter(
    (span) =>
      standsWithin(block, range, span) &&
      !shutsContents(markLocks(span.mark), supersededSpan(spans, span, range))
  );
}

/** Whether a control inside this one holds the whole stretch, which is what supersedes a group */
function supersededSpan(
  spans: readonly ControlSpan[],
  span: ControlSpan,
  range: StepRange
): boolean {
  return spans.some(
    (inner) =>
      inner !== span && coversWhole(span, inner) && coversWhole(inner, range)
  );
}

/**
 * Whether the container this node stands as refuses the step, its extent being the node.
 *
 * A stretch covering it and taking it away is the container being deleted as one, which the
 * deletion clause answers whole. Anything else reaches the contents, and a container with no
 * content has none a mark laid across it could reach, so it refuses nothing there.
 * Nothing inside supersedes a group: the stretch stands outside the container on both sides.
 */
function containerShut(
  node: PMNode,
  span: StepRange,
  range: EditedRange
): boolean {
  if (!coversWhole(range, span)) return false;
  const locks = containerLocks(node);
  return range.takesAway
    ? locks.deletion
    : shutsAlone(locks) && node.content.size > 0;
}

/** One content control holding nothing, standing as a node of its own, as the one spot it covers */
export interface EmptyControl {
  node: PMNode;
  span: StepRange;
}

/**
 * Every control holding nothing that stands among the inlines of this textblock, each as the one
 * spot it covers.
 *
 * Such a control carries what it states in its own attributes rather than in a mark
 * (`docx/wrappers`), so `controlSpans` never meets it and the walk below never reaches it:
 * a textblock is where `nodesBetween` is told to stop.
 *
 * One walk answers both the lock guard and the menu that lifts a lock
 * (`editor/commands/lockCommands`), so the two cannot come to disagree about what stands here. It
 * looks for controls holding nothing and for no other carrier: both callers judge what it finds by
 * rules written for a node with nothing inside it.
 */
export function emptyControlsIn(block: Textblock): EmptyControl[] {
  const found: EmptyControl[] = [];
  block.node.forEach((child, offset) => {
    if (!isEmptyInlineControl(child)) return;
    const from = block.start + offset;
    found.push({ node: child, span: { from, to: from + child.nodeSize } });
  });
  return found;
}

/**
 * Whether any control this stretch meets refuses the step, each control judged by how much of it
 * the stretch covers.
 *
 * A container a control stands around is met here as the one whole thing it is, which is the shape
 * a row or column deletion writes, and the shape a block control is taken away in. A stretch that
 * merely runs into the container reaches its contents or nothing at all, and that is
 * `reachesLockedContainer`'s question: the two ends of a cell are what a change to the cell itself
 * covers, a new column width above all.
 * The outermost container the stretch covers whole is the one that answers, since the walk stops
 * at the first refusal; a stretch it lets through is then judged again against everything inside.
 */
function rangeShut(doc: PMNode, range: EditedRange): boolean {
  if (reachesLockedContainer(doc, range)) return true;
  let shut = false;
  doc.nodesBetween(range.from, range.to, (node, pos) => {
    if (shut) return false;
    if (controlAttrsOf(node) !== null) {
      if (containerShut(node, { from: pos, to: pos + node.nodeSize }, range)) {
        shut = true;
      }
      // What the container holds is judged on its own, each control by its own terms
      return !shut;
    }
    if (!node.isTextblock) return true;
    const block: Textblock = { node, start: pos + 1 };
    const spans = controlSpans(block);
    // Never assigned, so a later textblock finding nothing cannot take an earlier refusal back
    shut ||= spans.some((span) => spanShut(block, spans, span, range));
    shut ||= emptyControlsIn(block).some((control) =>
      containerShut(control.node, control.span, range)
    );
    return false;
  });
  return shut;
}

/**
 * Whether this stretch reaches contents a lock shuts: text inside a control that shuts its
 * contents, or what a locked container holds, the container itself included.
 *
 * This is the question about editing what stands there rather than about taking it away, so every
 * control the stretch meets answers with its contents clause. It is what the mark intent is
 * answered by, which is the stretch a character, link or lock edit is about to mark.
 */
function rangeTouchesLocked(doc: PMNode, from: number, to: number): boolean {
  return rangeShut(doc, { from, to, takesAway: false });
}

/**
 * Whether something inserted at this spot would land inside a locked control, whether it stands as
 * a mark or as a container.
 */
export function insertionInsideLocked(doc: PMNode, pos: number): boolean {
  const $pos = doc.resolve(pos);
  const inside = controlsAcross($pos);
  return (
    marksShut(inside) ||
    lockedContainerContent($pos, inside.length > 0) !== null
  );
}

/** Whether a lock shuts editing what stands in this stretch, where it stands */
function markShut(doc: PMNode, from: number, to: number): boolean {
  return from === to
    ? insertionInsideLocked(doc, from)
    : rangeTouchesLocked(doc, from, to);
}

/** Whether a lock shuts putting something in place of what stands in this stretch */
export function replaceShut(doc: PMNode, from: number, to: number): boolean {
  return from === to
    ? insertionInsideLocked(doc, from)
    : rangeShut(doc, { from, to, takesAway: true });
}

/**
 * Whether a lock shuts editing where this selection stands, which is what a menu that would lift a
 * lock is built on (`editor/commands/lockCommands`).
 *
 * This is a reading of the selection rather than of an edit - the lock guard answers an edit
 * (`./guards`) - and it names the locks alone, which is what the menu says. A caret is shut by
 * standing inside a control rather than against its edge, which is the same rule an insertion
 * follows.
 * A control locked against deletion alone shuts nothing here: its contents stand open, so editing
 * where it stands goes through, and only taking the control away is refused.
 */
export function selectionShut(selection: Selection, doc: PMNode): boolean {
  return selection.ranges.some((range) =>
    markShut(doc, range.$from.pos, range.$to.pos)
  );
}

/**
 * The stretches a step really rewrites, and what it does to each.
 *
 * A step working around a gap (`ReplaceAroundStep`) puts back what stands in the gap untouched,
 * so only its two ends count. That is what lets a paragraph holding a locked control still be
 * given a new alignment or indent, both of which rewrite the paragraph around its content.
 * Null for a step that has no such stretch.
 */
function editedRanges(step: Step): EditedRange[] | null {
  if (step instanceof ReplaceAroundStep) {
    return [
      { from: step.from, to: step.gapFrom, takesAway: true },
      { from: step.gapTo, to: step.to, takesAway: true },
    ];
  }
  if (step instanceof ReplaceStep) {
    return [{ from: step.from, to: step.to, takesAway: true }];
  }
  if (step instanceof AddMarkStep || step instanceof RemoveMarkStep) {
    return [{ from: step.from, to: step.to, takesAway: false }];
  }
  return null;
}

function rangeAllowed(doc: PMNode, range: EditedRange): boolean {
  return range.from < range.to
    ? !rangeShut(doc, range)
    : !insertionInsideLocked(doc, range.from);
}

/** Whether this node would carry a lock into wherever the slice it stands in lands */
function plantedLock(node: PMNode): boolean {
  if (node.isInline) return lockedMarkOf(node) !== null;
  // A locked container with nothing inside it is the carrier of a change to the container's own
  // attributes (`setNodeMarkup`), which puts no content anywhere
  return isLockedContainer(node) && node.content.size > 0;
}

function lockedInside(content: Fragment): boolean {
  let found = false;
  content.descendants((node) => {
    if (found) return false;
    if (plantedLock(node)) found = true;
    return !found;
  });
  return found;
}

/**
 * Whether the step plants locked content somewhere.
 * A copy made inside the editor - dragging a stretch of text with Alt held - puts in the very
 * slice it was taken from and deletes nothing, so where it lands tells us nothing.
 */
function plantsLocked(step: Step): boolean {
  const carried =
    step instanceof ReplaceStep || step instanceof ReplaceAroundStep
      ? step.slice.content
      : null;
  return carried !== null && lockedInside(carried);
}

/**
 * Whether the step puts down one of the things a container's control states.
 *
 * What a cell records about itself is not its contents and stays open, which is what lets a column
 * holding a locked cell still be given a new width. What the control states is the one thing a
 * container records that a step of that very shape may not touch, so that lifting a lock stays the
 * business of the command that carries the pass for it, and a `w:group` cannot be put down at all.
 */
function clearsContainerLock(step: Step, doc: PMNode): boolean {
  if (step instanceof AttrStep) {
    if (step.value === true) return false;
    const at = doc.nodeAt(step.pos);
    const names = controlAttrsOf(at);
    if (!names) return false;
    const locks = containerLocks(at);
    if (step.attr === names.contentsLocked) return locks.contents;
    if (step.attr === names.deletionLocked) return locks.deletion;
    if (step.attr === names.group) return locks.group;
    return false;
  }
  if (!(step instanceof ReplaceAroundStep)) return false;
  // The shape `setNodeMarkup` writes: the container standing here is replaced by one built afresh
  const was = containerLocks(doc.nodeAt(step.from));
  const now = containerLocks(step.slice.content.firstChild);
  return (
    (was.contents && !now.contents) ||
    (was.deletion && !now.deletion) ||
    (was.group && !now.group)
  );
}

function stepAllowed(step: Step, doc: PMNode): boolean {
  if (plantsLocked(step) || clearsContainerLock(step, doc)) return false;
  const ranges = editedRanges(step);
  if (ranges) return ranges.every((range) => rangeAllowed(doc, range));
  // A step that rewrites one node where it stands. Nothing in the package writes one today - a
  // new image size replaces the image node instead - so this stands for a consumer's own step
  if (
    step instanceof AttrStep ||
    step instanceof AddNodeMarkStep ||
    step instanceof RemoveNodeMarkStep
  ) {
    return (
      lockedContainerContent(doc.resolve(step.pos), false) === null &&
      lockedMarkOf(doc.nodeAt(step.pos)) === null
    );
  }
  // Anything else - a document attribute, a step a consumer brought - covers no content to protect
  return true;
}

/** Whether a lock shuts what this intent means to do where it stands */
function intentShut(doc: PMNode, intent: EditIntent): boolean {
  switch (intent.kind) {
    case "insert":
      return insertionInsideLocked(doc, intent.at);
    case "block":
      return insideLockedContainer(doc, intent.at);
    case "mark":
      return markShut(doc, intent.from, intent.to);
    case "replace":
      return replaceShut(doc, intent.from, intent.to);
    default: {
      const unmodelled: never = intent;
      return unmodelled;
    }
  }
}

/**
 * The locks the document carries, as `./guards` registers them.
 *
 * Every pass lifts it: unlocking is the one edit that may reach into a lock, every step the
 * history replays is the reverse of a step that passed the guard when it was made, and the other
 * two carry what an edit that passed does to a control (`controlLifted`, `controlKept`).
 */
export const lockGuard: StepGuard = {
  name: "lock",
  liftedBy: [unlockAllowed, historyReplay, controlLifted, controlKept],
  step: (step, before) => stepAllowed(step, before),
  shuts: (intent, state) => intentShut(state.doc, intent),
};
