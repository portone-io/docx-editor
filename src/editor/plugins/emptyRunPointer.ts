import { Plugin, TextSelection } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";
import { isEmptyRun } from "../../schema/emptyRuns";

/** Whether a press at this point lands on the box the blank at `pos` is drawn as */
function pressesBlank(
  view: EditorView,
  pos: number,
  event: MouseEvent
): boolean {
  const dom = view.nodeDOM(pos);
  if (!(dom instanceof HTMLElement)) return false;
  const box = dom.getBoundingClientRect();
  return (
    box.width > 0 && event.clientX >= box.left && event.clientX <= box.right
  );
}

/**
 * Puts the caret after a run holding no characters when the blank it is drawn as is pressed.
 *
 * Text takes its formatting from the nearest character shown before the caret (`../formatSource`),
 * so a caret dropped on the left half of the blank would carry on the words before it rather than
 * fill the blank. After it, what is written there takes the blank's formatting and fills it.
 *
 * The blank's box has no height, so a press never lands on its element and `handleClickOn` never
 * sees it; a press on its left half resolves to the position before it, and its box tells that
 * press from one on the character before. A Shift-click extends the selection instead.
 */
export function emptyRunPointer(): Plugin {
  return new Plugin({
    props: {
      handleClick(view, pos, event) {
        if (event.shiftKey) return false;
        const blank = view.state.doc.resolve(pos).nodeAfter;
        if (!blank || !isEmptyRun(blank) || !pressesBlank(view, pos, event)) {
          return false;
        }
        view.dispatch(
          view.state.tr.setSelection(
            TextSelection.create(view.state.doc, pos + blank.nodeSize)
          )
        );
        return true;
      },
    },
  });
}
