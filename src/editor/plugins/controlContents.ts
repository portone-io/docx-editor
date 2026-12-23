/**
 * Keeps an inline content control standing through an edit of what it holds
 * (`spec/notes/contentControls.md`).
 *
 * An inline control is a mark, and the mark is not inclusive, so ProseMirror carries it over a
 * replacement only where it stands on both sides of it. Nothing of the control stands past its
 * end, so typing, a composition or a paste over everything the control holds, or over its end,
 * would write the new text beside the control, and a deletion of everything it holds would take
 * the control away with its text.
 *
 * The lock guard reads such a replacement as an edit of the contents (`schema/locks`), and this
 * appends what makes it one: the control laid back over what the edit wrote or, where the edit
 * wrote nothing, the control left standing as one holding nothing (`docx/wrappers`).
 *
 * The caret such an edit leaves at the end of the control stays inside it, and so does the one
 * left beside a control the edit emptied: what is typed, composed or pasted there next goes into
 * the control rather than beside it, until the caret moves. A caret the user places against the
 * edge of a control still stands outside it.
 *
 * What is written where a run holding no characters gave the formatting (`../formatSource`) takes
 * that run's formatting and fills it, a paste included: the run goes, and where it stood inside
 * open controls, the controls are laid over what was written, so a caret placed in a control's
 * blank writes into the control.
 */

import { Mark, type Node as PMNode, type Slice } from "prosemirror-model";
import {
  type EditorState,
  Plugin,
  PluginKey,
  TextSelection,
  type Transaction,
} from "prosemirror-state";
import {
  Mapping,
  ReplaceAroundStep,
  ReplaceStep,
  type Step,
  type StepMap,
} from "prosemirror-transform";
import type { EditorView } from "prosemirror-view";
import type { FormattingContext } from "../../docx/formatting";
import { docxSchema } from "../../schema";
import {
  controlAttrs,
  controlFactsOf,
  isEmptyInlineControl,
  OWN_CONTROL_ATTRS,
} from "../../schema/controlAttrs";
import { displayOnly } from "../../schema/displayDerivation";
import { isEmptyRun } from "../../schema/emptyRuns";
import {
  controlsKept,
  outlivesEdit,
  sameControl,
  wrapperStands,
} from "../../schema/keptControls";
import { showsAsCaret } from "../../schema/keptMarkers";
import {
  controlKept,
  controlLifted,
  controlsWrittenInto,
  historyReplay,
  type StepRange,
} from "../../schema/locks";
import { isRangeMarker } from "../../schema/preservedFragments";
import {
  innermostDepth,
  isWrapperType,
  wrapperMarks,
  wrappersOf,
} from "../../schema/wrappers";
import { documentFormatting } from "../documentStyles";
import {
  formatSourceAt,
  placeholderIn,
  runOf,
  sameRun,
  withRun,
} from "../formatSource";

/** Where the caret keeps writing into the controls it wrote into, while it stays there */
type Continuing = {
  at: number;
  /** The formatting of what it wrote over, which a control left holding nothing cannot hold */
  format: readonly Mark[];
} | null;

const controlContentsKey = new PluginKey<Continuing>(
  "docxEditorControlContents"
);

/** What this plugin hands its own state, told apart from a transaction saying nothing */
interface ContinuingMeta {
  continuing: Continuing;
}

/**
 * The passes that say a change is no edit of the contents. A history replay puts back a state that
 * was already settled, a re-derivation writes no content, and the other two are what an edit does
 * to a control rather than an edit of their own.
 */
const NOT_AN_EDIT = [historyReplay, displayOnly, controlLifted, controlKept];

function userEdit(tr: Transaction): boolean {
  return (
    tr.docChanged &&
    tr.getMeta("appendedTransaction") === undefined &&
    !NOT_AN_EDIT.some((pass) => tr.getMeta(pass) === true)
  );
}

/** Every content control this inline node wears, outermost first */
function controlsOf(node: PMNode | null | undefined): readonly Mark[] {
  return node ? wrappersOf(node, docxSchema.marks.sdt) : [];
}

/** The control a node holding nothing stands for, as the mark it wears once it holds text again */
function controlOfEmpty(node: PMNode): Mark {
  return docxSchema.marks.sdt.create({
    depth: innermostDepth(node.marks) + 1,
    key: node.attrs.key,
    ...controlAttrs(
      OWN_CONTROL_ATTRS,
      controlFactsOf(OWN_CONTROL_ATTRS, node.attrs)
    ),
  });
}

/** The control this mark stands for, as the node it stands as once it holds nothing */
function emptyOf(control: Mark, wearing: readonly Mark[]): PMNode {
  return docxSchema.nodes.sdtEmptyInline.create(
    {
      key: control.attrs.key,
      ...controlAttrs(
        OWN_CONTROL_ATTRS,
        controlFactsOf(OWN_CONTROL_ATTRS, control.attrs)
      ),
    },
    null,
    wearing
  );
}

function wearsControl(node: PMNode | null | undefined, control: Mark): boolean {
  return controlsOf(node).some((worn) => sameControl(worn, control));
}

/**
 * The controls a caret at this spot writes into when it continues: those ending here, the one
 * standing here holding nothing among them.
 */
function controlsContinued(doc: PMNode, pos: number): readonly Mark[] {
  const $pos = doc.resolve(pos);
  const before = $pos.nodeBefore;
  if (!before) return [];
  const after = controlsOf($pos.nodeAfter);
  const own = isEmptyInlineControl(before) ? [controlOfEmpty(before)] : [];
  return [...controlsOf(before), ...own].filter(
    (control) =>
      outlivesEdit(control) && !after.some((other) => other.eq(control))
  );
}

/** One edit that wrote into controls, as the stretch it wrote in the document that came out */
interface Written {
  /** The controls it wrote into, outermost first */
  controls: readonly Mark[];
  from: number;
  to: number;
  /** The node the controls began at, whose formatting and wrappers the controls' text wore */
  first: PMNode | null;
}

/**
 * What was written where a run holding no characters, or a control's placeholder, gave the
 * formatting, in the document that came out
 */
interface Fill {
  /** The runs holding no characters it filled, which go. null where it took a placeholder's place */
  runs: StepRange | null;
  /** The run mark the placeholder wore, the only one that gives way. A rich paste brings another */
  worn?: Mark | null;
  /** What was written */
  written: StepRange;
  /** The run mark that was given, which it takes where `restyles` */
  run: Mark | null;
  /** Whether it takes that mark, rather than keeping the marks the caret was given on purpose */
  restyles: boolean;
}

/** What these transactions wrote, in the document that came out */
interface Writes {
  /** The stretches written into controls */
  written: Written[];
  filled: Fill[];
}

/** What a step puts in, at the stretch it puts it in place of */
interface Insertion {
  from: number;
  to: number;
  slice: Slice;
}

function insertionOf(step: Step): Insertion | null {
  if (step instanceof ReplaceStep) {
    return { from: step.from, to: step.to, slice: step.slice };
  }
  // A paste whose last paragraph stands deeper than the one it lands in carries the text after
  // the caret into that paragraph around a gap, and puts its own in front of it
  if (step instanceof ReplaceAroundStep) {
    return { from: step.from, to: step.gapFrom, slice: step.slice };
  }
  return null;
}

/**
 * Every stretch these transactions wrote into a control, and every run holding no characters they
 * filled, in the document that came out.
 *
 * A step writes into a control when it replaces a stretch the control holds, up to all of it
 * (`controlsWrittenInto`), when it puts content in at the spot a caret continuing inside a
 * control stood, or when it fills a run holding no characters that stands inside the control.
 */
function writtenStretches(
  transactions: readonly Transaction[],
  continuing: Continuing,
  storedBefore: readonly Mark[] | null,
  formatting: FormattingContext
): Writes {
  const maps: StepMap[] = transactions.flatMap((tr) => tr.mapping.maps);
  const writes: Writes = { written: [], filled: [] };
  let index = 0;
  let stored = storedBefore;
  for (const tr of transactions) {
    const edit = userEdit(tr);
    // Text typed with marks the caret was given was formatted on purpose; a paste carries its own
    const restyles = stored === null || pasted(tr);
    stored = tr.storedMarks;
    tr.steps.forEach((step, stepIndex) => {
      const at = index;
      index += 1;
      const insertion = edit ? insertionOf(step) : null;
      if (insertion === null) return;
      const doc = tr.docs[stepIndex] ?? tr.doc;
      const rest = new Mapping(maps.slice(at + 1));
      const from = rest.map(insertion.from, 1);
      const writtenTo = Math.max(
        from,
        rest.map(insertion.from + insertion.slice.size, -1)
      );
      const fill = stepFill(doc, insertion, formatting);
      if (fill !== null) {
        const through = new Mapping(maps.slice(at));
        writes.filled.push({
          runs: fill.runs && {
            from: through.map(fill.runs.from, 1),
            to: through.map(fill.runs.to, -1),
          },
          worn: fill.worn,
          written: { from, to: writtenTo },
          run: fill.run,
          restyles,
        });
      }
      const found =
        step instanceof ReplaceStep
          ? stepControls(doc, step, continuing, maps.slice(0, at))
          : null;
      const into = found ?? fill;
      if (into === null || into.controls.length === 0) return;
      writes.written.push({
        controls: into.controls,
        first: into.first,
        from,
        to: writtenTo,
      });
    });
  }
  return writes;
}

/**
 * Whether the slice puts text in. An Enter splitting a paragraph puts in none, and neither does a
 * comment's markers being laid around a stretch, which write nothing in the run beside them.
 */
function writesText(slice: Slice): boolean {
  let found = false;
  slice.content.descendants((node) => {
    if (node.isText) found = true;
    return !found;
  });
  return found;
}

/** Whether the transaction is a paste or a drop, which carries the marks of its own */
function pasted(tr: Transaction): boolean {
  const event: unknown = tr.getMeta("uiEvent");
  return event === "paste" || event === "drop";
}

/**
 * The runs holding no characters an insertion at a caret fills (`../formatSource`), the formatting
 * they give, the controls around them it writes into, and the first of the runs. null where it
 * fills none. A control going with any edit (`w:temporary`) goes with the runs. An insertion over
 * a control's placeholder is given the formatting of what takes its place.
 */
function stepFill(
  doc: PMNode,
  insertion: Insertion,
  formatting: FormattingContext
):
  | (Pick<Written, "controls" | "first"> & Pick<Fill, "runs" | "run" | "worn">)
  | null {
  const { from, to } = insertion;
  if (!showsAsCaret(doc.resolve(from), doc.resolve(to))) {
    const held = placeholderIn(doc, from, to, formatting);
    return (
      held && {
        runs: null,
        run: held.heir,
        worn: held.worn,
        controls: [],
        first: null,
      }
    );
  }
  if (!writesText(insertion.slice)) return null;
  const source = formatSourceAt(doc, insertion.from);
  const runs = source?.fills ?? null;
  const first = runs === null ? null : doc.nodeAt(runs.from);
  if (source === null || runs === null || first === null) return null;
  return {
    runs,
    run: source.run,
    controls: controlsOf(first).filter(outlivesEdit),
    first,
  };
}

/** The controls one step writes into, and what the content it replaced wore. null for none */
function stepControls(
  doc: PMNode,
  step: ReplaceStep,
  continuing: Continuing,
  before: readonly StepMap[]
): Pick<Written, "controls" | "first"> | null {
  if (step.from < step.to) {
    const controls = controlsKept(doc, step.from, step.to);
    if (controls.length === 0) return null;
    const spans = controlsWrittenInto(doc, step.from, step.to);
    const innermost = Math.max(...spans.map((span) => span.from));
    return {
      controls: controls.map(({ mark }) => mark),
      first: doc.nodeAt(innermost),
    };
  }
  // A marker the guards put back beside the caret is not written there
  if (continuing === null || step.slice.content.content.every(isRangeMarker)) {
    return null;
  }
  if (new Mapping(before).map(continuing.at) !== step.from) return null;
  const controls = controlsContinued(doc, step.from);
  if (controls.length === 0) return null;
  return { controls, first: doc.resolve(step.from).nodeBefore };
}

/**
 * The marks a caret continuing after these controls writes with: the formatting of what they held
 * and the wrappers around it, the controls among them.
 */
function marksWith(
  worn: readonly Mark[],
  controls: readonly Mark[]
): readonly Mark[] {
  let set: readonly Mark[] = Mark.none;
  for (const mark of [...worn, ...controls]) set = mark.addToSet(set);
  return set;
}

/** The markup of the range markers standing in front of the control in its paragraph */
function markersAhead(doc: PMNode, control: Mark): ReadonlySet<unknown> {
  let ahead: ReadonlySet<unknown> | null = null;
  doc.descendants((node) => {
    if (ahead !== null) return false;
    const at = node.children.findIndex((child) => wearsControl(child, control));
    if (at < 0) return !node.inlineContent;
    const before = node.children.slice(0, at).filter(isRangeMarker);
    ahead = new Set(before.map(({ attrs }) => attrs.xml));
    return false;
  });
  return ahead ?? new Set();
}

/** The spot beside this one behind these markers and in front of the others standing there */
function spotBehind(
  doc: PMNode,
  pos: number,
  ahead: ReadonlySet<unknown>
): number {
  let spot = pos;
  for (;;) {
    const before = doc.resolve(spot).nodeBefore;
    if (!before || !isRangeMarker(before)) break;
    spot -= before.nodeSize;
  }
  for (let at = spot; ; ) {
    const after = doc.resolve(at).nodeAfter;
    if (!after || !isRangeMarker(after)) return spot;
    at += after.nodeSize;
    if (ahead.has(after.attrs.xml)) spot = at;
  }
}

/**
 * Lays each control back over what the edit wrote into it, and leaves one that holds nothing any
 * more standing as a node where its text stood, among the same markers as in the document `before`.
 */
function keepControls(
  tr: Transaction,
  written: readonly Written[],
  before: PMNode
): void {
  const settled = tr.steps.length;
  for (const stretch of written) {
    const since = tr.mapping.slice(settled);
    const from = since.map(stretch.from, 1);
    const $from = tr.doc.resolve(from);
    if (!$from.parent.inlineContent) continue;
    // What a paste wrote past the paragraph the control stands in cannot be inside it
    const to = Math.min(since.map(stretch.to, -1), $from.end());
    if (to > from) {
      for (const control of stretch.controls) {
        if (!wearsControl(tr.doc.nodeAt(from), control)) {
          tr.addMark(from, to, control);
        }
      }
    }
    const gone = stretch.controls.filter(
      (control) => !wrapperStands(tr.doc, control)
    );
    const innermost = gone.at(-1);
    if (innermost === undefined) continue;
    const spot = spotBehind(tr.doc, from, markersAhead(before, innermost));
    tr.insert(spot, emptyOf(innermost, wrappersAround(tr.doc, stretch, gone)));
  }
}

/**
 * Gives a caret continuing beside a control holding nothing the marks the text there wore. A
 * `w:group` is left out, since text wearing one is refused, and is laid over what is written.
 */
function storeContinued(tr: Transaction, continuing: Continuing): void {
  const node = continuing && tr.doc.resolve(continuing.at).nodeBefore;
  if (!node || !isEmptyInlineControl(node) || tr.storedMarks !== null) return;
  const controls = [...node.marks, controlOfEmpty(node)].filter(
    (mark) => mark.attrs.group !== true
  );
  tr.setStoredMarks(marksWith(continuing.format, controls));
}

/**
 * Leaves each control this deletion empties standing in the deletion itself. Appended to it, the
 * node would make the history lose where the deletion was, and what is written there next would
 * take an undo of its own.
 */
export function keepEmptiedControls(
  deletion: Transaction,
  state: EditorState
): Transaction {
  const formatting = documentFormatting(state);
  const { written } = writtenStretches([deletion], null, null, formatting);
  keepControls(deletion, written, deletion.before);
  return deletion;
}

/**
 * The wrappers a control left holding nothing stands inside: those the text it held stood inside,
 * outside the control, that are still there - another control emptied with it among them.
 */
function wrappersAround(
  doc: PMNode,
  stretch: Written,
  gone: readonly Mark[]
): readonly Mark[] {
  const ordered = stretch.first ? wrapperMarks(stretch.first) : [];
  const innermost = gone.at(-1);
  const inside = ordered.findIndex(
    (mark) =>
      innermost !== undefined &&
      mark.type === innermost.type &&
      sameControl(mark, innermost)
  );
  return ordered
    .slice(0, inside < 0 ? 0 : inside)
    .filter(
      (mark) =>
        gone.some(
          (control) => mark.type === control.type && sameControl(control, mark)
        ) || wrapperStands(doc, mark)
    );
}

/**
 * Takes away each node standing for a control that holds text again beside it, which is what
 * typing into a control the caret emptied leaves: the text wears the control, and the node that
 * stood for it while it held nothing would be a second copy of it.
 */
function dropRefilled(tr: Transaction, written: readonly Written[]): void {
  const blocks = new Set<number>();
  for (const stretch of written) {
    const $at = tr.doc.resolve(tr.mapping.map(stretch.from, 1));
    if ($at.parent.inlineContent) blocks.add($at.before());
  }
  const refilled: { from: number; to: number }[] = [];
  for (const before of blocks) {
    const block = tr.doc.nodeAt(before);
    if (!block) continue;
    block.forEach((child, offset, index) => {
      if (!isEmptyInlineControl(child)) return;
      const beside = [block.maybeChild(index - 1), block.maybeChild(index + 1)];
      const refills = beside.some((node) =>
        controlsOf(node).some((control) => sameControl(child, control))
      );
      const from = before + 1 + offset;
      if (refills) refilled.push({ from, to: from + child.nodeSize });
    });
  }
  for (const { from, to } of refilled.reverse()) tr.delete(from, to);
}

/** Whether nothing but range markers stands between the two spots */
function standsBeside(doc: PMNode, a: number, b: number): boolean {
  return showsAsCaret(doc.resolve(a), doc.resolve(b));
}

/** The marks for a caret where a placeholder was taken away and nothing written yet. null for none */
function marksLeft(
  { doc, mapping, selection }: Transaction,
  filled: readonly Fill[],
  stored: readonly Mark[] | null
): readonly Mark[] | null {
  const { empty, $from } = selection;
  const left = filled.find(
    ({ runs, written: { from, to } }) =>
      runs === null &&
      from === to &&
      empty &&
      standsBeside(doc, mapping.map(from), $from.pos)
  );
  return left ? withRun(stored ?? $from.marks(), left.run) : stored;
}

/** Gives what was written the formatting of what it filled */
function restyleFilled(tr: Transaction, filled: readonly Fill[]): void {
  const runType = docxSchema.marks.run;
  for (const { written, run, restyles, worn } of filled) {
    if (!restyles) continue;
    const from = tr.mapping.map(written.from, 1);
    const $from = tr.doc.resolve(from);
    if (!$from.parent.inlineContent) continue;
    // What a paste wrote past the paragraph the runs stood in took no formatting from them
    const to = Math.min(tr.mapping.map(written.to, -1), $from.end());
    const differing: StepRange[] = [];
    tr.doc.nodesBetween(from, to, (node, pos) => {
      if (
        !node.isText &&
        !(node.isInline && node.type.allowsMarkType(runType))
      ) {
        return;
      }
      const own = runOf(node);
      if (sameRun(own, run)) return;
      if (worn !== undefined && !sameRun(own, worn)) return;
      differing.push({
        from: Math.max(pos, from),
        to: Math.min(pos + node.nodeSize, to),
      });
    });
    for (const range of differing) {
      tr.removeMark(range.from, range.to, runType);
      if (run !== null) tr.addMark(range.from, range.to, run);
    }
  }
}

/** Takes away the runs holding no characters that what was written filled */
function dropFilled(tr: Transaction, filled: readonly Fill[]): void {
  // Two steps of one edit may fill the same runs, which go once
  const runs = new Map<number, number>();
  for (const { runs: stretch } of filled) {
    if (stretch === null) continue;
    const from = tr.mapping.map(stretch.from, 1);
    const to = tr.mapping.map(stretch.to, -1);
    if (from >= to) continue;
    tr.doc.nodesBetween(from, to, (node, pos) => {
      if (isEmptyRun(node)) runs.set(pos, pos + node.nodeSize);
      return node.isBlock;
    });
  }
  const lastFirst = [...runs].sort(([a], [b]) => b - a);
  for (const [from, to] of lastFirst) tr.delete(from, to);
}

/**
 * Where the caret keeps writing into a control after this change: where an edit that wrote into a
 * control left it, or where it already continued, as long as a control still ends there.
 */
function continuingAfter(
  tr: Transaction,
  { written, filled }: Writes,
  previous: Continuing
): Continuing {
  const caret =
    tr.selection instanceof TextSelection ? tr.selection.$cursor : null;
  if (!caret || controlsContinued(tr.doc, caret.pos).length === 0) {
    return null;
  }
  const at = caret.pos;
  const wrote = written.find(({ to }) =>
    standsBeside(tr.doc, tr.mapping.map(to, 1), at)
  );
  if (wrote) {
    const marks = marksLeft(tr, filled, wrote.first?.marks ?? null) ?? [];
    return { at, format: marks.filter((mark) => !isWrapperType(mark.type)) };
  }
  if (previous === null || tr.mapping.map(previous.at) !== at) return null;
  return previous.at === at ? previous : { ...previous, at };
}

/**
 * How long after a composition ends a caret read in front of an emptied control is not the user's.
 * ProseMirror reads the browser's caret 20 ms after the end, or as the next composition opens, in
 * a transaction nothing tells from another, and no key follows the one ending it this soon.
 */
const CARET_READ_MS = 50;

/**
 * Takes back the move into the text before an emptied control, which draws nothing, that the end of
 * a composition makes. A press of the pointer there is the user's own.
 */
function resumed(
  tr: Transaction,
  moves: readonly Transaction[],
  was: Continuing
): Continuing {
  const { selection, doc } = tr;
  if (!was || !selection.empty || selection.head + 1 !== was.at) return null;
  if (!isEmptyInlineControl(doc.nodeAt(selection.head))) return null;
  if (moves.some((move) => move.getMeta("pointer"))) return null;
  tr.setSelection(TextSelection.create(doc, was.at));
  return was;
}

export function controlContents(): Plugin<Continuing> {
  let live: EditorView | null = null;
  let reading: ReturnType<typeof setTimeout> | undefined;
  return new Plugin<Continuing>({
    key: controlContentsKey,
    state: {
      init: () => null,
      apply(tr, value, oldState, newState): Continuing {
        const meta: ContinuingMeta | undefined = tr.getMeta(controlContentsKey);
        if (meta !== undefined) return meta.continuing;
        if (value === null || tr.getMeta(historyReplay) === true) return null;
        if (tr.docChanged) {
          return { ...value, at: tr.mapping.map(value.at) };
        }
        return newState.selection.eq(oldState.selection) ? value : null;
      },
    },
    view(view) {
      live = view;
      return {
        destroy() {
          clearTimeout(reading);
          live = null;
        },
      };
    },
    props: {
      handleDOMEvents: {
        compositionend() {
          clearTimeout(reading);
          reading = setTimeout(() => {
            reading = undefined;
          }, CARET_READ_MS);
          return false;
        },
      },
    },
    appendTransaction(transactions, oldState, newState) {
      const composing = live?.composing === true;
      const was = controlContentsKey.getState(oldState) ?? null;
      const { written, filled } = writtenStretches(
        transactions,
        was,
        oldState.storedMarks,
        documentFormatting(newState)
      );
      const previous = controlContentsKey.getState(newState) ?? null;
      const tr = newState.tr.setMeta(controlKept, true);
      // The controls go on before the runs come off, so a control never stands on nothing in
      // between those two steps
      keepControls(tr, written, oldState.doc);
      dropRefilled(tr, written);
      restyleFilled(tr, filled);
      dropFilled(tr, filled);
      const continuing = transactions.some(userEdit)
        ? continuingAfter(tr, { written, filled }, previous)
        : (previous ??
          (reading && !composing ? resumed(tr, transactions, was) : null));
      // Stored marks are how ProseMirror ends a composition, so none are set under an open one.
      // A plugin settling the edit drops them, so they are given again behind it
      if (!composing) {
        storeContinued(tr, continuing);
        const marks = marksLeft(tr, filled, tr.storedMarks);
        if (marks !== tr.storedMarks) tr.setStoredMarks(marks);
      }
      if (!tr.docChanged && !tr.storedMarksSet && continuing === previous) {
        return null;
      }
      const meta: ContinuingMeta = { continuing };
      return tr.setMeta(controlContentsKey, meta);
    },
  });
}
