import {
  Mark,
  type NodeType,
  type Node as PMNode,
  type ResolvedPos,
} from "prosemirror-model";
import type { EditorState } from "prosemirror-state";
import {
  type FormattingContext,
  resolveParagraph,
  resolveRun,
} from "../docx/formatting";
import { NOTE_NUMBER_ELEMENTS } from "../docx/notes/newNote";
import { dressingOf, markRunProps } from "../docx/paragraphMark";
import { ownBackground } from "../docx/runProps";
import { docxSchema } from "../schema";
import { isEmptyRun } from "../schema/emptyRuns";
import {
  controlsWrittenInto,
  drawsNothing,
  type StepRange,
} from "../schema/locks";
import { wrapperMarks } from "../schema/wrappers";
import { documentFormatting } from "./documentStyles";
import { paragraphPPr } from "./paragraphEdits";
import { paragraphPlacementAt } from "./paragraphPlacement";

export interface FormatSource {
  /** The run mark what is written takes, null for none */
  run: Mark | null;
  /** The runs holding no characters what is written fills, where one of them gave the formatting */
  fills: StepRange | null;
}

function runOf(node: Pick<PMNode, "marks">): Mark | null {
  return docxSchema.marks.run.isInSet(node.marks) ?? null;
}

export function sameRun(a: Mark | null, b: Mark | null): boolean {
  return a === null || b === null ? a === b : a.eq(b);
}

/**
 * Whether text written beside this run holding no characters can take its place.
 *
 * Written text never takes a wrapper on, so filling the run would take a wrapper that stood on
 * nothing else away with it. Only a control can be laid over the text again, where it is open; any
 * other wrapper keeps its run.
 */
export function fillable(doc: PMNode, pos: number, node: PMNode): boolean {
  if (!isEmptyRun(node)) return false;
  const open = controlsWrittenInto(doc, pos, pos + node.nodeSize).map(
    (span) => span.mark
  );
  return wrapperMarks(node).every(
    (wrapper) =>
      wrapper.type === docxSchema.marks.sdt &&
      open.some((control) => control.eq(wrapper))
  );
}

const REFERENCES: readonly NodeType[] = [
  docxSchema.nodes.noteReference,
  docxSchema.nodes.commentReference,
];

/** Whether this calls a note or a comment, or is the number a note's own text opens with */
function isReference(node: PMNode): boolean {
  return (
    REFERENCES.includes(node.type) ||
    NOTE_NUMBER_ELEMENTS.includes(node.attrs.element)
  );
}

/**
 * Whether the node shows a character text written at this position takes the formatting of. A
 * reference, and a link or a placeholder the text does not go into, wear a look that is not the
 * text's; a run holding no characters is among them where it is drawn as a blank the text fills.
 */
function lendsLook($pos: ResolvedPos, node: PMNode, at: number): boolean {
  if (drawsNothing(node)) {
    const run = runOf(node);
    return (
      run !== null &&
      ownBackground(run) !== null &&
      fillable($pos.doc, at, node)
    );
  }
  const around = [$pos.nodeBefore, $pos.nodeAfter];
  return (
    !isReference(node) &&
    dressingOf(node).every((wrapper) =>
      around.every((beside) => beside && wrapper.isInSet(beside.marks))
    )
  );
}

/** The index of the nearest child that matches, looking before the caret first. null for none */
function nearest(
  $pos: ResolvedPos,
  matches: (node: PMNode, pos: number) => boolean
): number | null {
  const parent = $pos.parent;
  const index = $pos.index();
  const at = (child: number) =>
    matches(parent.child(child), $pos.posAtIndex(child));
  for (let child = index - 1; child >= 0; child -= 1) {
    if (at(child)) return child;
  }
  for (let child = index; child < parent.childCount; child += 1) {
    if (at(child)) return child;
  }
  return null;
}

/** The run holding no characters at this index, and those beside it wearing its marks */
function filledFrom($pos: ResolvedPos, index: number): StepRange {
  const parent = $pos.parent;
  const source = parent.child(index);
  const joins = (at: number) => {
    const node = parent.maybeChild(at);
    return (
      node !== null &&
      isEmptyRun(node) &&
      sameRun(runOf(node), runOf(source)) &&
      Mark.sameSet(wrapperMarks(node), wrapperMarks(source))
    );
  };
  let first = index;
  while (joins(first - 1)) first -= 1;
  let last = index;
  while (joins(last + 1)) last += 1;
  return { from: $pos.posAtIndex(first), to: $pos.posAtIndex(last + 1) };
}

/**
 * Word's rule: the nearest text with a look to lend, before the caret else after it, then the nearest
 * of what else is drawn, such as an image, and a run holding no characters only where the paragraph
 * shows none of these. null where none is there, which leaves the paragraph mark (`marksWrittenAt`).
 *
 * A run holding no characters gives the formatting only where what is written fills it, so a blank
 * the text cannot take the place of is passed over and never stands painted twice.
 */
export function formatSourceAt(doc: PMNode, pos: number): FormatSource | null {
  const $pos = doc.resolve(pos);
  const parent = $pos.parent;
  if (!parent.inlineContent) return null;
  if ($pos.textOffset > 0) {
    return { run: runOf(parent.child($pos.index())), fills: null };
  }
  const lender = (text: boolean) =>
    nearest(
      $pos,
      (node, at) =>
        (node.isText || isEmptyRun(node)) === text && lendsLook($pos, node, at)
    );
  const source =
    lender(true) ??
    lender(false) ??
    nearest($pos, (node, at) => fillable(doc, at, node));
  if (source === null) return null;
  const node = parent.child(source);
  return {
    run: runOf(node),
    fills: isEmptyRun(node) ? filledFrom($pos, source) : null,
  };
}

/** The run mark the properties of the paragraph mark come to (`docx/paragraphMark`). null for none */
export function paragraphMarkRun(
  $pos: ResolvedPos,
  formatting: FormattingContext
): Mark | null {
  const pPr = paragraphPPr($pos.parent);
  const rPr = markRunProps(pPr);
  if (rPr === null) return null;
  const placement = paragraphPlacementAt($pos.doc, $pos.before());
  const paragraph = resolveParagraph(pPr, formatting, placement);
  return docxSchema.marks.run.create({
    rPr,
    format: resolveRun(rPr, paragraph, formatting),
  });
}

/**
 * The marks text written at this position takes, where the rule above parts from what ProseMirror
 * reads off the node beside it. null where the two agree.
 */
export function ruledMarksAt(
  $pos: ResolvedPos,
  formatting: FormattingContext
): readonly Mark[] | null {
  if ($pos.parent.type !== docxSchema.nodes.paragraph) return null;
  const source = formatSourceAt($pos.doc, $pos.pos);
  const run = source ? source.run : paragraphMarkRun($pos, formatting);
  const own = $pos.marks();
  if (sameRun(runOf({ marks: own }), run)) return null;
  const others = docxSchema.marks.run.removeFromSet(own);
  return run === null ? others : run.addToSet(others);
}

/** The marks plain text put in at this position takes, those stored on a caret standing there first */
export function marksWrittenAt(
  state: EditorState,
  $pos: ResolvedPos
): readonly Mark[] {
  const stored = $pos.pos === state.selection.from ? state.storedMarks : null;
  return (
    stored ?? ruledMarksAt($pos, documentFormatting(state)) ?? $pos.marks()
  );
}
