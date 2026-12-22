import { Plugin, TextSelection } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";
import { meetsMarkers } from "../../schema/keptMarkers";
import { plainTextPaste } from "../clipboard/parser";
import { marksWrittenOver } from "../formatSource";
import { pastedPastMarkers, selectionToEdges } from "../markerEdits";

function selectToEdges(view: EditorView): void {
  const selection = selectionToEdges(view.state);
  if (selection) view.dispatch(view.state.tr.setSelection(selection));
}

/**
 * Types over the selection itself where it takes in a range marker or stands beside one. Within one
 * paragraph ProseMirror leaves that to the browser and reads the result back, which says neither
 * that all of a bookmark's text went nor what the new text is to look like.
 */
function typeOverMarkers(view: EditorView, event: KeyboardEvent): boolean {
  const { selection } = view.state;
  if (!(selection instanceof TextSelection)) return false;
  const { $from, $to } = selection;
  const text = String.fromCharCode(event.charCode);
  if (
    !$from.sameParent($to) ||
    /[\r\n]/.test(text) ||
    selection.empty ||
    !meetsMarkers($from, $to)
  ) {
    return false;
  }
  const insert = () => {
    const { tr } = view.state;
    const marks = marksWrittenOver(view.state, selection);
    return (marks ? tr.setStoredMarks(marks) : tr)
      .insertText(text)
      .scrollIntoView();
  };
  if (
    !view.someProp("handleTextInput", (handle) =>
      handle(view, $from.pos, $to.pos, text, insert)
    )
  ) {
    view.dispatch(insert());
  }
  return true;
}

/**
 * Carries out what a browser or ProseMirror would do to a selection holding invisible range
 * markers as if they were not there (`../markerEdits`). It stands behind the clipboard and the
 * tables, which settle first what a paste puts in and whether it goes into cells.
 */
export function markedText(): Plugin {
  return new Plugin({
    props: {
      handleDOMEvents: {
        cut(view) {
          selectToEdges(view);
          return false;
        },
        drop(view) {
          if (view.dragging) selectToEdges(view);
          return false;
        },
      },
      handleKeyPress: typeOverMarkers,
      handlePaste(view, event, slice) {
        if (slice.size === 0) return false;
        const tr = pastedPastMarkers(
          view.state,
          slice,
          plainTextPaste(view, event)
        );
        if (tr === null) return false;
        view.dispatch(
          tr.scrollIntoView().setMeta("paste", true).setMeta("uiEvent", "paste")
        );
        return true;
      },
    },
  });
}
