/**
 * Keys not handled here are taken by ProseMirror's base keymap.
 */

import { chainCommands } from "prosemirror-commands";
import { undoInputRule } from "prosemirror-inputrules";
import { keydownHandler } from "prosemirror-keymap";
import type { Attrs, Node as PMNode } from "prosemirror-model";
import { type Command, Plugin } from "prosemirror-state";
import { goToNextCell } from "prosemirror-tables";
import { canSplit } from "prosemirror-transform";
import { splitParagraphAttrs } from "../../docx/cloning";
import { toParagraphFormat } from "../../model/format";
import { docxSchema } from "../../schema";
import { isBlockControl } from "../../schema/controlAttrs";
import type { NoteKind } from "../../schema/stories";
import {
  removeEmptyBlockControl,
  skipEmptyBlockControlAfter,
  skipEmptyBlockControlBefore,
} from "../blockControlEdits";
import { insertLineBreak, insertPageBreak } from "../commands/breakCommands";
import {
  toggleBold,
  toggleItalic,
  toggleStrike,
  toggleUnderline,
} from "../commands/formattingCommands";
import { redo, undo } from "../commands/historyCommands";
import { activeLinkSpan } from "../commands/linkCommands";
import {
  decreaseListLevel,
  increaseListLevel,
  leaveEmptyListItem,
} from "../commands/listCommands";
import { insertEndnote, insertFootnote } from "../commands/noteCommands";
import { insertTab, moveAcrossTab } from "../commands/tabCommands";
import {
  deleteBeyondEmptyControlsAfter,
  deleteBeyondEmptyControlsBefore,
} from "../inlineControlEdits";
import { openLinkPanel } from "./linkPanel";

const insertTabFromKeyboard: Command = (state, dispatch, view) => {
  // The visible link card is the next browser tab stop for a selected link.
  if (!state.selection.empty && activeLinkSpan(state)) return false;
  return insertTab(state, dispatch, view);
};

function listLevelCommand(command: Command): Command {
  return (state, dispatch, view) => {
    const format = toParagraphFormat(state.selection.$from.parent.attrs.format);
    if (!format?.numbering) return false;
    command(state, dispatch, view);
    return true;
  };
}

/**
 * Splits the paragraph on Enter.
 *
 * The newly created paragraph inherits the original paragraph's formatting as is (the same
 * behavior as Word), but not what named the original: `docx/cloning` decides which half carries
 * the identifiers and which one carries the section break.
 *
 * The half left standing is rewritten only where the policy actually changed something, so an
 * ordinary Enter stays the single step it was and reaches no further than the spot it split.
 */
const splitParagraph: Command = (state, dispatch) => {
  if (state.selection.$from.parent.type !== docxSchema.nodes.paragraph) {
    return false;
  }

  const tr = state.tr;
  if (!state.selection.empty) tr.deleteSelection();
  const at = tr.mapping.map(state.selection.$from.pos);
  const $at = tr.doc.resolve(at);
  const parent = $at.parent;
  if (parent.type !== docxSchema.nodes.paragraph) return false;

  const { before, after } = splitParagraphAttrs(parent);
  const types = [{ type: docxSchema.nodes.paragraph, attrs: after }];
  if (!canSplit(tr.doc, at, 1, types)) return false;
  if (dispatch) {
    const beforePos = $at.before();
    tr.split(at, 1, types);
    if (!keptEveryAttr(parent, before)) {
      tr.setNodeMarkup(beforePos, null, before);
    }
    dispatch(tr.scrollIntoView());
  }
  return true;
};

/**
 * Whether the policy handed back every attr of the paragraph exactly as it stood.
 *
 * A rewritten value is a fresh string or null where the original held something else, and a value
 * carried over is the very one the node holds, so identity answers this without walking into the
 * derived display values.
 */
function keptEveryAttr(paragraph: PMNode, attrs: Attrs): boolean {
  return Object.keys(paragraph.attrs).every(
    (name) => attrs[name] === paragraph.attrs[name]
  );
}

/**
 * Whether the caret stands in the empty paragraph that keeps two tables apart, which Backspace
 * would otherwise take away and leave Word reading the two `w:tbl` siblings as one table.
 *
 * The paragraph is judged by what holds it rather than by its depth: the body and a block-level
 * content control both lay their blocks down as one sequence, so two tables inside one control are
 * siblings exactly as two tables under the body are. A cell's paragraphs are not that sequence.
 */
const preserveTableFollowingParagraph: Command = (state) => {
  const { $from } = state.selection;
  if (
    !state.selection.empty ||
    $from.parent.type !== docxSchema.nodes.paragraph ||
    $from.parent.content.size !== 0 ||
    $from.parentOffset !== 0
  ) {
    return false;
  }

  const container = $from.node(-1);
  const holdsBlocks =
    container.type === docxSchema.nodes.doc || isBlockControl(container);
  const paragraphIndex = $from.index(-1);
  return (
    holdsBlocks &&
    paragraphIndex > 0 &&
    container.child(paragraphIndex - 1).type.spec.tableRole === "table"
  );
};

/**
 * Takes the key even with nothing left to redo. Under Caps Lock, Shift+Ctrl+Z arrives as a
 * lowercase `z`, and where its binding answers false the keymap runs the one without Shift: undo.
 */
const redoWithShift: Command = (state, dispatch, view) => {
  redo(state, dispatch, view);
  return true;
};

/** The undo and redo keys on their own, so that a view which took editing away can still run them */
const historyKeymap: Record<string, Command> = {
  "Mod-z": undo,
  "Mod-y": redo,
  "Shift-Mod-z": redoWithShift,
};

/**
 * Keeps undo and redo on their keys where the keymap above cannot reach them.
 *
 * A view that took editing away drops every keydown before the keymap plugin sees it
 * (`view.editable || !(event.type in editHandlers)` in prosemirror-view), so a commenter, who is
 * given no caret, would have no way to take a comment back. A DOM handler is asked ahead of that
 * check. An editable view leaves the keys to the keymap plugin, which would otherwise run them a
 * second time.
 */
export function historyKeys(): Plugin {
  const runHistoryKeys = keydownHandler(historyKeymap);
  return new Plugin({
    props: {
      handleDOMEvents: {
        keydown: (view, event) => {
          if (view.editable || !runHistoryKeys(view, event)) return false;
          event.preventDefault();
          return true;
        },
      },
    },
  });
}

/**
 * Whether the editor is running on a Mac, which decides the Mod key and what the system takes
 * before a page sees it.
 */
export function onMac(): boolean {
  return typeof navigator !== "undefined" && navigator.platform.includes("Mac");
}

/**
 * The key each kind of note is put in on.
 *
 * They are Word's own, except that Word for Windows' endnote key is the system's on a Mac:
 * Cmd+Option+D hides the Dock, so the editor is never asked about it, and Word for Mac puts an
 * endnote on Cmd+Option+E. The footnote key is the same on both, which is Google Docs' as well.
 */
export const NOTE_KEYS: Readonly<Record<NoteKind, string>> = {
  footnote: "Mod-Alt-f",
  endnote: onMac() ? "Mod-Alt-e" : "Mod-Alt-d",
};

export const docxKeymap: Record<string, Command> = {
  Enter: chainCommands(leaveEmptyListItem, splitParagraph),
  "Shift-Enter": insertLineBreak,
  // Word and Google Docs both put a page break on this key, so it needs no learning
  "Mod-Enter": insertPageBreak,
  // `undoInputRule` comes first because it answers false unless the last transaction was an input
  // rule, and the commands after it report the key handled wherever a control stands beside the
  // caret. Then: a control holding nothing is never taken away by the key - between blocks the
  // caret passes to the line beyond it, inside a paragraph the key passes over it and takes what
  // stands beyond instead - a control holding one empty paragraph goes whole rather than being
  // opened up, and the empty paragraph after a table keeps adjacent tables separate without
  // changing imported documents.
  Backspace: chainCommands(
    undoInputRule,
    skipEmptyBlockControlBefore,
    deleteBeyondEmptyControlsBefore,
    removeEmptyBlockControl,
    preserveTableFollowingParagraph
  ),
  Delete: chainCommands(
    skipEmptyBlockControlAfter,
    deleteBeyondEmptyControlsAfter,
    removeEmptyBlockControl
  ),
  ...historyKeymap,
  "Mod-b": toggleBold,
  "Mod-i": toggleItalic,
  "Mod-u": toggleUnderline,
  // The one strikethrough key Word and Google Docs agree on
  "Mod-Shift-x": toggleStrike,
  // The link key Word and Google Docs share. It opens the panel over the selection, and with
  // nothing there to link it reports that it did nothing, so the browser keeps its own Cmd+K
  "Mod-k": openLinkPanel,
  [NOTE_KEYS.footnote]: insertFootnote,
  [NOTE_KEYS.endnote]: insertEndnote,
  // Inside a table, moving between cells comes first (Word does the same).
  // In a list paragraph outside a table it shifts the level; an ordinary paragraph gets a document tab.
  Tab: chainCommands(
    goToNextCell(1),
    listLevelCommand(increaseListLevel),
    insertTabFromKeyboard
  ),
  "Shift-Tab": chainCommands(
    goToNextCell(-1),
    listLevelCommand(decreaseListLevel)
  ),
  ArrowLeft: moveAcrossTab("left", false),
  ArrowRight: moveAcrossTab("right", false),
  "Shift-ArrowLeft": moveAcrossTab("left", true),
  "Shift-ArrowRight": moveAcrossTab("right", true),
};
