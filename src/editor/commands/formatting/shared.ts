/** Shared text-piece discovery for formatting reads and edits. */

import type { Mark, Node as PMNode } from "prosemirror-model";
import type { EditorState } from "prosemirror-state";
import { type RunFormat, toRunFormat } from "../../../model/format";
import { docxSchema } from "../../../schema";
import { intentOver } from "../../../schema/guards";
import { drawsNothing, lockGuard } from "../../../schema/locks";
import { documentFormatting } from "../../documentStyles";
import { fillable, marksWrittenAt, paragraphMarkRun } from "../../formatSource";
import { type ParagraphSpot, selectedParagraphs } from "../../paragraphEdits";

/** One piece of text whose formatting is to be edited */
export interface TextPiece {
  from: number;
  to: number;
  /** The run mark this text carries. Null for text with no formatting */
  mark: Mark | null;
  /** The formatting XML of the paragraph the text sits in. Used to check for style inheritance */
  pPr: string | null;
  /** The effective formatting visible on screen */
  format: RunFormat | null;
  /** The position of the paragraph whose mark this is, where it is no text. null for text */
  markedAt: number | null;
}

export function text(value: unknown): string | null {
  return typeof value === "string" ? value : null;
}

export function runMarkOf(marks: readonly Mark[]): Mark | null {
  return marks.find((mark) => mark.type === docxSchema.marks.run) ?? null;
}

export function piece(
  from: number,
  to: number,
  marks: readonly Mark[],
  parent: PMNode | null,
  markedAt: number | null = null
): TextPiece {
  const mark = runMarkOf(marks);
  return {
    from,
    to,
    mark,
    pPr: text(parent?.attrs.pPr),
    format: toRunFormat(mark?.attrs.format ?? parent?.attrs.styleRun),
    markedAt,
  };
}

/**
 * The text pieces inside the selection.
 * Non-text content is skipped. A tab is text in the model and shares its OOXML run properties,
 * so character formatting reaches it along with the visible characters around it.
 * Selections with several ranges, such as a table cell selection, go down the same path.
 */
export function textPieces(state: EditorState): TextPiece[] {
  const pieces: TextPiece[] = [];
  for (const range of state.selection.ranges) {
    const from = range.$from.pos;
    const to = range.$to.pos;
    state.doc.nodesBetween(from, to, (node, pos, parent) => {
      if (!node.isText) return true;
      const start = Math.max(pos, from);
      const end = Math.min(pos + node.nodeSize, to);
      if (start < end) pieces.push(piece(start, end, node.marks, parent));
      return false;
    });
  }
  return pieces;
}

/** The paragraphs the selection reaches that show no text */
function emptyLines(state: EditorState): ParagraphSpot[] {
  return selectedParagraphs(state).filter(({ node }) =>
    node.children.every(drawsNothing)
  );
}

/**
 * What holds the formatting of the empty lines the selection reaches: the mark of each paragraph, and
 * the runs holding no characters that text typed there would fill.
 */
export function emptyLinePieces(state: EditorState): TextPiece[] {
  return emptyLines(state).flatMap(({ pos, node }) => {
    const at = pos + 1;
    const mark = paragraphMarkRun(
      state.doc.resolve(at),
      documentFormatting(state)
    );
    const pieces = [piece(at, at, mark ? [mark] : [], node, pos)];
    node.forEach((child, offset) => {
      const from = at + offset;
      if (!fillable(state.doc, from, child)) return;
      pieces.push(piece(from, from + child.nodeSize, child.marks, node));
    });
    return pieces;
  });
}

/** The formatting that text typed at this position will follow */
function writtenPiece(state: EditorState, pos: number): TextPiece {
  const $pos = state.doc.resolve(pos);
  return piece(pos, pos, marksWrittenAt(state, $pos), $pos.parent);
}

/** When the selection is collapsed, the formatting that text typed next will follow */
export function caretPiece(state: EditorState): TextPiece {
  return writtenPiece(state, state.selection.from);
}

/**
 * What the state of a format is read from: the caret, else the selected text, else the empty lines a
 * selection of no text reaches. Pieces that are not open are left out of a selection.
 */
export function shownPieces(
  state: EditorState,
  open: (target: TextPiece) => boolean
): TextPiece[] {
  if (state.selection.empty) return [caretPiece(state)];
  const pieces = textPieces(state).filter(open);
  return pieces.length > 0
    ? pieces
    : emptyLines(state)
        .map(({ pos }) => writtenPiece(state, pos + 1))
        .filter(open);
}

/**
 * The formatting a toolbar reads, excluding locked text as it does during editing.
 * Document protection prevents edits, but must not hide the selected text's actual formatting.
 * Commands separately ask all guards before deciding what they can change.
 */
export function activePieces(state: EditorState): TextPiece[] {
  return shownPieces(
    state,
    (target) =>
      !lockGuard.shuts(intentOver(target.from, target.to, "mark"), state)
  );
}
