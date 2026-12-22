/**
 * What a content control says about outliving an edit of its contents, appended to the edit that
 * caused it (`spec/notes/contentControls.md`).
 *
 * Neither `w:temporary` nor `w:showingPlcHdr` can be answered by preserving the control's opening
 * XML, so the first edit inside a control carrying one lifts the wrapper or rewrites that XML
 * without the flag. Appending it is what puts it in the history beside the edit, so one undo takes
 * the two back together.
 */

import { type Mark, type Node as PMNode, Slice } from "prosemirror-model";
import { Plugin, type Transaction } from "prosemirror-state";
import { Mapping, ReplaceAroundStep } from "prosemirror-transform";
import { editSdtPrefix } from "../../docx/sdt";
import {
  type ControlAttrNames,
  type ControlFacts,
  controlAttrs,
  controlAttrsOf,
  controlFactsOf,
  goesWithEdit,
  isBlockControl,
  NO_CONTROL,
  OWN_CONTROL_ATTRS,
} from "../../schema/controlAttrs";
import { displayOnly } from "../../schema/displayDerivation";
import {
  controlKept,
  controlLifted,
  controlSpans,
  historyReplay,
} from "../../schema/locks";
import { changesOnlyComments } from "../../schema/protection";

interface Range {
  from: number;
  to: number;
}

/** A stretch of the new document a step rewrote, and what stood there in the one it was given */
interface Rewrite extends Range {
  before: Range & { doc: PMNode };
}

/**
 * The stretches of the new document these transactions rewrote.
 *
 * Each step's own map names them in the document that step made, so what follows it is mapped over
 * them to bring every stretch into the coordinates of the document that came out at the end.
 */
function rewritten(transactions: readonly Transaction[]): Rewrite[] {
  const whole = new Mapping();
  for (const transaction of transactions)
    whole.appendMapping(transaction.mapping);
  const rewrites: Rewrite[] = [];
  let index = 0;
  for (const transaction of transactions) {
    transaction.mapping.maps.forEach((map, step) => {
      const rest = whole.slice(index + 1);
      const doc = transaction.docs[step] ?? transaction.doc;
      map.forEach((from, to, start, end) => {
        rewrites.push({
          from: rest.map(start, -1),
          to: rest.map(end, 1),
          before: { from, to, doc },
        });
      });
      index += 1;
    });
  }
  return rewrites;
}

/**
 * Whether a rewrite changed what stands between these two ends of a control's contents.
 *
 * What was put in is read where it ended up, which at an edge may be either side of it. What was
 * taken out from an edge leaves nothing there to read, so `tookOut` answers for a stretch that
 * only touches one.
 */
function edited(
  rewrites: readonly Rewrite[],
  { from, to }: Range,
  tookOut: (rewrite: Rewrite) => boolean
): boolean {
  return rewrites.some(
    (rewrite) =>
      (rewrite.from < to && rewrite.to > from) ||
      (rewrite.from <= to && rewrite.to >= from && tookOut(rewrite))
  );
}

/**
 * Whether a stretch meeting the edge of a container's contents did more than rewrite the container's
 * own attributes, which puts one token in the place of one and leaves what stands inside alone.
 */
function pastOwnToken({ from, to, before }: Rewrite): boolean {
  return !(to - from === 1 && before.to - before.from === 1);
}

/** Whether the control this mark stands for held some of what was there, or stood on both sides of it */
function heldBy(mark: Mark, { doc, from, to }: Rewrite["before"]): boolean {
  return from < to
    ? doc.rangeHasMark(from, to, mark)
    : mark.isInSet(doc.resolve(from).marks());
}

/** The opening XML with the placeholder flag taken out. null where it cannot be rewritten */
function withoutPlaceholderFlag(prefix: string | null): string | null {
  return prefix === null
    ? null
    : editSdtPrefix(prefix, [["showingPlcHdr", null]]);
}

/** Whether either property has anything to say about an edit inside this control */
function acts(control: ControlFacts): boolean {
  return control.temporary || control.showingPlaceholder;
}

/**
 * Takes the wrapper away from one container, or rewrites its opening XML without the placeholder
 * flag. A block control is replaced by the blocks it holds; a wrapped cell or row keeps the node
 * and loses what the control said about it.
 */
function settleContainer(
  tr: Transaction,
  node: PMNode,
  pos: number,
  names: ControlAttrNames,
  control: ControlFacts
): void {
  const at = tr.mapping.map(pos);
  const end = tr.mapping.map(pos + node.nodeSize);
  // The lock that keeps the wrapper says nothing about the placeholder flag, dropped either way
  if (goesWithEdit(control)) {
    if (isBlockControl(node)) {
      // The blocks stay put as the step's gap, so nothing locked inside is planted anywhere
      tr.step(
        new ReplaceAroundStep(at, end, at + 1, end - 1, Slice.empty, 0, true)
      );
      return;
    }
    tr.setNodeMarkup(at, undefined, {
      ...node.attrs,
      ...controlAttrs(names, NO_CONTROL),
    });
    return;
  }
  if (!control.showingPlaceholder) return;
  const prefix = withoutPlaceholderFlag(control.prefix);
  if (prefix === null) return;
  tr.setNodeMarkup(at, undefined, {
    ...node.attrs,
    ...controlAttrs(names, { ...control, prefix, showingPlaceholder: false }),
  });
}

/** The same for an inline control, which is a mark over the stretch of runs it wrapped */
function settleMark(
  tr: Transaction,
  span: { from: number; to: number; mark: Mark },
  control: ControlFacts
): void {
  const from = tr.mapping.map(span.from);
  const to = tr.mapping.map(span.to);
  if (goesWithEdit(control)) {
    tr.removeMark(from, to, span.mark);
    return;
  }
  if (!control.showingPlaceholder) return;
  const prefix = withoutPlaceholderFlag(control.prefix);
  if (prefix === null) return;
  tr.removeMark(from, to, span.mark);
  tr.addMark(
    from,
    to,
    span.mark.type.create({
      ...span.mark.attrs,
      ...controlAttrs(OWN_CONTROL_ATTRS, {
        ...control,
        prefix,
        showingPlaceholder: false,
      }),
    })
  );
}

function settleDocument(
  tr: Transaction,
  doc: PMNode,
  rewrites: Rewrite[]
): void {
  doc.descendants((node, pos) => {
    // A carrier with no content has no interior an edit could reach - the two ends `edited` is
    // asked about would come out inverted - so neither property acts
    const names = node.content.size > 0 ? controlAttrsOf(node) : null;
    if (names) {
      const container = controlFactsOf(names, node.attrs);
      const contents = { from: pos + 1, to: pos + node.nodeSize - 1 };
      if (acts(container) && edited(rewrites, contents, pastOwnToken)) {
        settleContainer(tr, node, pos, names, container);
      }
    }
    if (!node.isTextblock) return true;
    for (const span of controlSpans({ node, start: pos + 1 })) {
      const inline = controlFactsOf(OWN_CONTROL_ATTRS, span.mark.attrs);
      if (!acts(inline)) continue;
      if (edited(rewrites, span, ({ before }) => heldBy(span.mark, before))) {
        settleMark(tr, span, inline);
      }
    }
    return false;
  });
}

/**
 * The passes a change may carry that say it is no edit of the contents.
 *
 * A history replay is the reverse of a step whose consequence was applied beside it and undone
 * beside it; a re-derivation of display values writes no content at all
 * (`schema/displayDerivation`); and what this plugin appends is the consequence rather than a
 * cause of one.
 */
const NOT_AN_EDIT = [historyReplay, displayOnly, controlLifted];

function anEdit(transaction: Transaction): boolean {
  return (
    transaction.docChanged &&
    !NOT_AN_EDIT.some((pass) => transaction.getMeta(pass) === true)
  );
}

/**
 * Applies both properties after every change that reached inside a control carrying one.
 *
 * The appended transaction carries the pass that lets a wrapper be lifted at all
 * (`schema/locks`): a control's edge and its lock both stand against the step that removes it,
 * and this is the one change neither speaks to.
 */
export function controlLifecycle(): Plugin {
  return new Plugin({
    appendTransaction(transactions, oldState, newState) {
      const changed = transactions.filter(anEdit);
      if (changed.length === 0) return null;
      const tr = newState.tr.setMeta(controlLifted, true);
      settleDocument(tr, newState.doc, rewritten(changed));
      if (!tr.docChanged) return null;
      // A step takes stored marks away, and those `controlContents` gave the caret are still to come
      const kept = transactions.findLast(
        (made) => made.getMeta(controlKept) === true && made.storedMarksSet
      );
      if (kept) tr.setStoredMarks(kept.storedMarks);
      return changesOnlyComments(oldState.doc, newState.doc) ? null : tr;
    },
  });
}
