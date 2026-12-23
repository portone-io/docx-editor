/**
 * Which content controls an edit leaves standing (`spec/notes/contentControls.md`).
 *
 * What keeps a control through an edit of its contents (`editor/plugins/controlContents`) and what
 * keeps a bookmark on that control (`./keptMarkers`) read it from here, so the two cannot disagree.
 */

import type { Fragment, Mark, Node as PMNode } from "prosemirror-model";
import { ReplaceStep, type Transform } from "prosemirror-transform";
import {
  controlFactsAt,
  controlFactsOf,
  goesWithEdit,
  isEmptyInlineControl,
  OWN_CONTROL_ATTRS,
} from "./controlAttrs";
import { docxSchema } from "./index";
import {
  type ControlSpan,
  controlSpans,
  controlsWrittenInto,
  coversWhole,
  type StepRange,
} from "./locks";
import type { MarkedRange } from "./preservedFragments";
import { wrappersOf } from "./wrappers";

/**
 * Whether two carriers stand for one and the same control: a mark and the node it stands as once
 * it holds nothing, or two marks that differ in nothing but the depth a node holding nothing
 * could not keep.
 */
export function sameControl(
  a: Pick<Mark, "attrs">,
  b: Pick<Mark, "attrs">
): boolean {
  return a.attrs.key === b.attrs.key && a.attrs.sdtPrefix === b.attrs.sdtPrefix;
}

/** Whether this node carries the wrapper, a control standing as the node itself included */
function carries(node: PMNode, wrapper: Mark): boolean {
  if (wrapper.type !== docxSchema.marks.sdt) return wrapper.isInSet(node.marks);
  return (
    (isEmptyInlineControl(node) && sameControl(node, wrapper)) ||
    wrappersOf(node, wrapper.type).some((worn) => sameControl(worn, wrapper))
  );
}

/** Whether a wrapper stands anywhere in this content */
export function wrapperStands(
  content: PMNode | Fragment,
  wrapper: Mark
): boolean {
  let found = false;
  content.descendants((node) => {
    if (found) return false;
    found = carries(node, wrapper);
    return !found;
  });
  return found;
}

/** Whether the control is kept through an edit at all, rather than going with it (`w:temporary`) */
export function outlivesEdit(control: Mark): boolean {
  return !goesWithEdit(controlFactsOf(OWN_CONTROL_ATTRS, control.attrs));
}

/** The inline controls replacing this stretch writes into and leaves standing, outermost first */
export function controlsKept(
  doc: PMNode,
  from: number,
  to: number
): ControlSpan[] {
  return controlsWrittenInto(doc, from, to).filter(({ mark }) =>
    outlivesEdit(mark)
  );
}

/** A change that takes all the text of these bookmarks away */
export interface Emptying {
  tr: Transform;
  bookmarks: readonly MarkedRange[];
  /** Where text that is moved lands, its control along with it */
  landing: PMNode | Fragment;
}

/**
 * Whether the change leaves this inline control standing where it stood. One it emptied stands
 * again as one holding nothing, unless its text was moved and took it along. The bookmarks' own ends
 * leave no control standing on them alone.
 */
export function controlLeft(
  { tr, bookmarks, landing }: Emptying,
  control: Mark,
  range: StepRange
): boolean {
  if (!outlivesEdit(control)) return false;
  const from = tr.mapping.map(range.from, -1);
  const to = tr.mapping.map(range.to, 1);
  let stands = false;
  tr.doc.nodesBetween(from, to, (node) => {
    stands ||=
      carries(node, control) &&
      !bookmarks.some(({ start, end }) =>
        [start.node, end.node].includes(node)
      );
    return !stands;
  });
  return (
    stands ||
    tr.steps.some(
      (step, index) =>
        step instanceof ReplaceStep &&
        controlsKept(tr.docs[index], step.from, step.to).some(({ mark }) =>
          mark.eq(control)
        ) &&
        (step.slice.size > 0 || !wrapperStands(landing, control))
    )
  );
}

/** Whether the change leaves standing the control this node is: a block, a row, a cell or an empty one */
function carrierLeft(tr: Transform, node: PMNode, pos: number): boolean {
  const control = controlFactsAt(node);
  if (control === null) return false;
  if (node.isLeaf) return !tr.mapping.mapResult(pos, 1).deleted;
  return !goesWithEdit(control) && !tr.mapping.mapResult(pos + 1).deletedAcross;
}

/** Whether the change leaves standing a control this stretch of the document before it held whole */
function holdsControlLeft(change: Emptying, range: StepRange): boolean {
  const { tr } = change;
  let found = false;
  tr.before.nodesBetween(range.from, range.to, (node, pos) => {
    if (found) return false;
    const whole = coversWhole(range, { from: pos, to: pos + node.nodeSize });
    found =
      (whole && carrierLeft(tr, node, pos)) ||
      (node.isTextblock &&
        controlSpans({ node, start: pos + 1 }).some(
          (span) =>
            coversWhole(range, span) && controlLeft(change, span.mark, span)
        ));
    return !found;
  });
  return found;
}

/** The bookmarks whose text goes and which stay all the same, on a control the change leaves standing */
export function leftOnControls(change: Emptying): ReadonlySet<string> {
  return new Set(
    change.bookmarks
      .filter(({ start, end }) =>
        holdsControlLeft(change, { from: start.to, to: end.from })
      )
      .map(({ range }) => range)
  );
}
