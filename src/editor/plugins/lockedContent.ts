/**
 * Rejects transactions no guard `schema/guards` registers would let through, the locks the document
 * carries and the protection the editor runs under (`schema/protection`) among them. A rejected IME
 * edit also ends the browser composition on the next frame so ProseMirror cannot remain stuck in
 * composing state.
 *
 * An edit that touches invisible range markers is let through with the steps that settle them added
 * to it here (`schema/keptMarkers`), so no state ever stands with half of a pair.
 */

import { Plugin } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";
import { transactionAllowed } from "../../schema/guards";
import { settleMarkers } from "../../schema/keptMarkers";

/**
 * Ends the composition the refusal has already broken, and redraws where it stood.
 *
 * Handing ProseMirror stored marks is the door it ends a composition through of its own accord
 * (`updateStateInner`), and it redraws whatever the composition left dirty in the same pass. The
 * marks handed over are the ones already in force where the caret stands, which is the value a
 * character typed there would have taken anyway, so nothing else about the state moves.
 */
function endComposition(view: EditorView): void {
  if (!view.composing) return;
  const marks = view.state.storedMarks ?? view.state.selection.$from.marks();
  view.dispatch(
    view.state.tr.setStoredMarks(marks).setMeta("addToHistory", false)
  );
}

export function lockedContent(): Plugin {
  let live: EditorView | null = null;
  let frame = 0;

  /** The refusal is answered on the frame after it, so the browser is done with the event first */
  const afterRefusal = () => {
    if (live?.composing !== true || frame !== 0) return;
    frame = requestAnimationFrame(() => {
      frame = 0;
      if (live) endComposition(live);
    });
  };

  return new Plugin({
    view(view) {
      live = view;
      return {
        destroy() {
          if (frame !== 0) cancelAnimationFrame(frame);
          frame = 0;
          live = null;
        },
      };
    },
    filterTransaction(tr, state) {
      const allowed = transactionAllowed(tr, state);
      if (allowed) settleMarkers(tr, state);
      else afterRefusal();
      return allowed;
    },
  });
}
