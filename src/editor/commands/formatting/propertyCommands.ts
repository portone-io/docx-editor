/**
 * The commands and the query one run property is edited and read through, built from the
 * property's row in the run property table.
 *
 * Each edit preserves the run's untouched XML: the row says which children of the rPr change,
 * and the mark keeps every other attr it wore.
 */

import type { Mark } from "prosemirror-model";
import type { Command, EditorState, Transaction } from "prosemirror-state";
import {
  type EditableRunKey,
  inheritedRunFormat,
  RUN_PROPERTIES,
  type RunSetting,
  resolveParagraph,
  resolveRun,
} from "../../../docx/formatting";
import { runPropsOf, withMarkRunProps } from "../../../docx/paragraphMark";
import {
  editRunProps,
  matchesRunEdit,
  type RunEdit,
} from "../../../docx/runProps";
import { docxSchema } from "../../../schema";
import { editShut, openStretches } from "../../../schema/guards";
import { documentFormatting } from "../../documentStyles";
import { marksWrittenAt } from "../../formatSource";
import { paragraphPlacementAt } from "../../paragraphPlacement";
import {
  activePieces,
  caretPiece,
  emptyLinePieces,
  shownPieces,
  type TextPiece,
  text,
  textPieces,
} from "./shared";

function editedMark<K extends EditableRunKey>(
  state: EditorState,
  target: TextPiece,
  edit: RunEdit<K>
): Mark | null {
  const context = documentFormatting(state);
  const rPr = text(target.mark?.attrs.rPr);
  const paragraph = resolveParagraph(
    target.pPr,
    context,
    paragraphPlacementAt(state.doc, target.from)
  );
  const next = editRunProps(
    { rPr, format: target.format },
    inheritedRunFormat(rPr, paragraph, context),
    edit
  );
  if (!next) return null;
  // Original values we do not read, such as rAttrs, are inherited as they are
  return docxSchema.marks.run.create({
    ...target.mark?.attrs,
    rPr: next.rPr,
    format: resolveRun(next.rPr, paragraph, context),
  });
}

/** Edits every piece from its own formatting. null where even one cannot be edited, which abandons them all */
function editedPieces<K extends EditableRunKey>(
  state: EditorState,
  pieces: readonly TextPiece[],
  edit: RunEdit<K>
): Transaction | null {
  const { tr } = state;
  for (const target of pieces) {
    const mark = editedMark(state, target, edit);
    if (!mark) return null;
    if (target.markedAt === null) {
      tr.addMark(target.from, target.to, mark);
      continue;
    }
    const pPr = withMarkRunProps(target.pPr, runPropsOf([mark]), "edited");
    tr.setNodeAttribute(target.markedAt, "pPr", pPr);
  }
  return tr;
}

/** The pieces the edit changes. One already in the desired state is left untouched, so its original XML survives */
function changedBy<K extends EditableRunKey>(
  pieces: readonly TextPiece[],
  edit: RunEdit<K>
): TextPiece[] {
  return pieces.filter((target) => !matchesRunEdit(target.format, edit));
}

function applyToSelection<K extends EditableRunKey>(
  state: EditorState,
  dispatch: ((tr: Transaction) => void) | undefined,
  edit: RunEdit<K>
): boolean {
  const pieces = openStretches(
    state,
    changedBy([...textPieces(state), ...emptyLinePieces(state)], edit),
    "mark"
  );
  const tr = pieces.length > 0 ? editedPieces(state, pieces, edit) : null;
  if (tr) dispatch?.(tr);
  return tr !== null;
}

/**
 * With a collapsed caret, the formatting is staged for the text typed next, so what settles it is
 * whether that text could go in at all. A line that shows no text takes it on as well, as in Word, so
 * that it is still there after the caret left.
 */
function applyToCaret<K extends EditableRunKey>(
  state: EditorState,
  dispatch: ((tr: Transaction) => void) | undefined,
  edit: RunEdit<K>
): boolean {
  const { $from, from } = state.selection;
  if (editShut(state, { kind: "insert", at: from })) return false;
  const target = caretPiece(state);
  if (matchesRunEdit(target.format, edit)) return false;
  const mark = editedMark(state, target, edit);
  const tr = editedPieces(state, changedBy(emptyLinePieces(state), edit), edit);
  if (!mark || !tr) return false;
  dispatch?.(tr.setStoredMarks(mark.addToSet(marksWrittenAt(state, $from))));
  return true;
}

function runEditCommand<K extends EditableRunKey>(edit: RunEdit<K>): Command {
  return (state, dispatch) =>
    state.selection.empty
      ? applyToCaret(state, dispatch, edit)
      : applyToSelection(state, dispatch, edit);
}

export interface RunPropertyCommands<K extends EditableRunKey> {
  /** Writes the value into the selection. Null withdraws the run's own setting, so the layers below decide again */
  set(value: RunSetting<K> | null): Command;
  /** Whether the property is on where the selection stands. It counts as on only when it is on everywhere */
  isActive(state: EditorState): boolean;
  /**
   * The same toggle convention as Word: if every character in the selection is already on, turn
   * them all off; otherwise switch them all on as `on`.
   */
  toggle(on: RunSetting<K>): Command;
}

export function runPropertyCommands<K extends EditableRunKey>(
  key: K
): RunPropertyCommands<K> {
  const property = RUN_PROPERTIES[key];
  const isOn = (target: TextPiece): boolean =>
    property.isOn(target.format ?? {});
  const set = (value: RunSetting<K> | null): Command =>
    runEditCommand({ key, value });
  return {
    set,
    isActive: (state) => {
      const pieces = activePieces(state);
      return pieces.length > 0 && pieces.every(isOn);
    },
    toggle: (on) => (state, dispatch) => {
      const pieces = shownPieces(
        state,
        (target) => openStretches(state, [target], "mark").length > 0
      );
      return set(pieces.every(isOn) ? null : on)(state, dispatch);
    },
  };
}
