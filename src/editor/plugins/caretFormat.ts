import {
  type EditorState,
  Plugin,
  TextSelection,
  type Transaction,
} from "prosemirror-state";
import type { EditorView } from "prosemirror-view";
import { documentFormatting } from "../documentStyles";
import { ruledMarksAt } from "../formatSource";

/** Gives the caret the marks the rule has for it, where they part from those beside it */
function caretFormatted(state: EditorState): Transaction | null {
  const { selection } = state;
  const caret = selection instanceof TextSelection ? selection.$cursor : null;
  const marks = caret && ruledMarksAt(caret, documentFormatting(state));
  return marks && state.tr.setStoredMarks(marks);
}

/**
 * Gives a caret the formatting of the character the rule in `../formatSource` finds, where a mark
 * the caret was given on purpose does not stand: a caret beside something that draws nothing
 * carries on the text the rule finds, one beside a blank takes the blank's formatting, which
 * `controlContents` then fills, and one in an empty paragraph takes its paragraph mark's.
 *
 * It stands behind `controlContents`, whose stored marks for a caret left inside a control win.
 */
export function caretFormat(): Plugin {
  let live: EditorView | null = null;
  return new Plugin({
    view(view) {
      live = view;
      return {
        destroy() {
          live = null;
        },
      };
    },
    appendTransaction(transactions, _oldState, newState) {
      const moved = transactions.some((tr) => tr.docChanged || tr.selectionSet);
      // Stored marks are how ProseMirror ends a composition, so none are set under an open one
      if (!moved || newState.storedMarks !== null || live?.composing === true) {
        return null;
      }
      return caretFormatted(newState);
    },
    props: {
      handleDOMEvents: {
        // The caret a document opens with came there by no transaction
        focus(view) {
          if (view.composing || view.state.storedMarks !== null) return false;
          const tr = caretFormatted(view.state);
          if (tr) view.dispatch(tr);
          return false;
        },
      },
    },
  });
}
