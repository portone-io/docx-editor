/** Custom text context menu with clipboard, comment, footnote, and optional locking actions. */

import {
  ClipboardPaste,
  Copy,
  Lock,
  LockOpen,
  type LucideIcon,
  MessageSquarePlus,
  Scissors,
  Trash2,
} from "lucide-react";
import type { EditorState } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";
import { Fragment, type ReactElement, useCallback, useId, useRef } from "react";
import { canAddComment } from "../editor/commands/commentCommands";
import {
  lockSelection,
  type SelectionLock,
  selectionLock,
  selectionTouchesLocked,
  unlockSelection,
} from "../editor/commands/lockCommands";
import { deleteSelectedText } from "../editor/markerEdits";
import { openCommentComposer } from "../editor/plugins/commentComposer";
import {
  closeTextMenu,
  type TextMenuAnchor,
} from "../editor/plugins/textContextMenu";
import type { SurfaceCapabilities } from "../editor/stories/storyView";
import { editsShut } from "../schema/protectionState";
import { editorClassNames } from "../styles/classNames";
import { LOCKED_NOTE, MenuNote } from "./MenuNote";
import { noteItems } from "./noteItems";
import { usePanelAtPoint } from "./panelPlacement";
import { commandRunner, type RunCommand } from "./runCommand";
import { modifierLabels } from "./shortcutLabels";
import { ICON_SIZE } from "./ToolbarButton";
import { useDismiss } from "./useDismiss";
import { useMenuKeyboard } from "./useMenuKeyboard";

/**
 * Cut and copy are handed to the browser from inside the click that asked for them, which is the
 * only moment a page is allowed to write to the clipboard. What lands there is then whatever
 * ProseMirror itself puts on the clipboard, so this menu keeps no copying path of its own.
 */
function clipboardCommand(view: EditorView, command: "cut" | "copy"): void {
  view.focus();
  document.execCommand(command);
}

interface ClipboardContent {
  html: string;
  text: string;
}

async function clipboardContent(): Promise<ClipboardContent> {
  const clipboard = navigator.clipboard;
  if (!clipboard) return { html: "", text: "" };
  try {
    if (clipboard.read) {
      const items = await clipboard.read();
      let html = "";
      let text = "";
      for (const item of items) {
        if (!html && item.types.includes("text/html")) {
          html = await (await item.getType("text/html")).text();
        }
        if (!text && item.types.includes("text/plain")) {
          text = await (await item.getType("text/plain")).text();
        }
      }
      if (html || text) return { html, text };
    }
  } catch {
    // The plain-text API may still be permitted when the richer read is not.
  }
  return {
    html: "",
    text: await clipboard.readText().catch(() => ""),
  };
}

/**
 * The menu's Paste, put in the way Ctrl+V puts one in.
 *
 * The editor's own paste path reads what the clipboard holds, so what the menu inserts and what
 * the keystroke inserts are the same thing, images and table cells included. The HTML decides
 * when there is any; the text is what a clipboard holding no markup leaves.
 */
async function pasteFromClipboard(view: EditorView): Promise<void> {
  const content = await clipboardContent();
  if (!content.html && !content.text) return;
  const data = new DataTransfer();
  if (content.html) data.setData("text/html", content.html);
  if (content.text) data.setData("text/plain", content.text);
  const event = new ClipboardEvent("paste", { clipboardData: data });
  view.focus();
  if (content.html && view.pasteHTML(content.html, event)) return;
  if (content.text) view.pasteText(content.text, event);
}

interface MenuItem {
  label: string;
  icon: LucideIcon;
  /** The keyboard shortcut for the same action, written on the right of the row */
  hint?: string;
  enabled: boolean;
  run: () => void;
}

/** Mixed locked and unlocked content offers Unlock first. */
function lockItem(lock: SelectionLock, run: RunCommand): MenuItem {
  const locking = {
    label: "Lock",
    icon: Lock,
    run: () => run(lockSelection),
  };
  switch (lock) {
    case "none":
    // Contents a control shuts on its own terms offer neither a lock nor a lift
    case "shut":
      return { ...locking, enabled: false };
    case "lockable":
      return { ...locking, enabled: true };
    case "locked":
    case "mixed":
      return {
        label: "Unlock",
        icon: LockOpen,
        enabled: true,
        run: () => run(unlockSelection),
      };
  }
}

export interface TextMenuProps {
  view: EditorView;
  state: EditorState;
  anchor: TextMenuAnchor;
  /** What the surface holding the caret takes, which the entries that put something in ask */
  takes: SurfaceCapabilities;
  /** Whether the entries that lock and unlock a stretch of text are offered */
  allowLocking?: boolean;
}

export function TextMenu({
  view,
  state,
  anchor,
  takes,
  allowLocking = false,
}: TextMenuProps): ReactElement {
  const box = useRef<HTMLDivElement | null>(null);
  const placement = usePanelAtPoint(box, anchor);
  const run = commandRunner(view);
  const close = useCallback(() => {
    closeTextMenu(view.state, (tr) => view.dispatch(tr));
    // Context menus take focus when opened.
    view.focus();
  }, [view]);
  useDismiss(box, true, close);
  const keys = useMenuKeyboard({ menu: box, onClose: close });
  const noteId = useId();

  const selected = !state.selection.empty;
  const shut = selectionTouchesLocked(state);
  const { mod } = modifierLabels();
  // A commenter gets what a reader of the text may do with it - copy it, and comment on it - while
  // the entries that change the body wait for a mode that lets the body be changed. The plugin
  // opens this menu over the selected text alone there, so neither entry is drawn dead
  const bodyOpen = !editsShut(state);
  const copy: MenuItem = {
    label: "Copy",
    icon: Copy,
    hint: `${mod}C`,
    enabled: selected,
    run: () => clipboardCommand(view, "copy"),
  };
  const groups: MenuItem[][] = [
    bodyOpen
      ? [
          {
            label: "Cut",
            icon: Scissors,
            hint: `${mod}X`,
            enabled: selected && !shut,
            run: () => clipboardCommand(view, "cut"),
          },
          copy,
          {
            label: "Paste",
            icon: ClipboardPaste,
            hint: `${mod}V`,
            enabled: !shut,
            run: () => {
              void pasteFromClipboard(view);
            },
          },
          {
            label: "Delete",
            icon: Trash2,
            enabled: selected && !shut,
            run: () => run(deleteSelectedText),
          },
        ]
      : [copy],
  ];
  const anchored: MenuItem[] = [
    {
      label: "Add comment",
      icon: MessageSquarePlus,
      enabled: canAddComment(state),
      run: () => run(openCommentComposer),
    },
  ];
  if (bodyOpen) {
    for (const note of noteItems(takes)) {
      anchored.push({
        label: note.label,
        icon: note.icon,
        hint: note.hint,
        enabled: note.command(state),
        run: () => run(note.command),
      });
    }
  }
  groups.push(anchored);
  if (allowLocking && bodyOpen) {
    groups.push([lockItem(selectionLock(state), run)]);
  }

  const choose = (item: MenuItem) => {
    // aria-disabled keeps the row focusable, so enforce it in the handler.
    if (!item.enabled) return;
    item.run();
    close();
  };

  return (
    <div
      ref={box}
      className={editorClassNames.menu}
      role="menu"
      aria-label="Text actions"
      aria-describedby={bodyOpen && shut ? noteId : undefined}
      {...keys}
      style={{
        left: placement?.left ?? anchor.clientX,
        top: placement?.top ?? anchor.clientY,
        visibility: placement ? undefined : "hidden",
      }}
    >
      {bodyOpen && shut && <MenuNote id={noteId} text={LOCKED_NOTE} />}
      {groups.map((group, index) => (
        <Fragment key={group[0].label}>
          {index > 0 && <hr className={editorClassNames.menuSeparator} />}
          {group.map((item) => {
            const Icon = item.icon;
            return (
              <button
                key={item.label}
                type="button"
                role="menuitem"
                className={editorClassNames.menuItem}
                aria-disabled={!item.enabled}
                onMouseDown={(event) => event.preventDefault()}
                onClick={() => choose(item)}
              >
                <Icon size={ICON_SIZE} aria-hidden="true" />
                {item.label}
                {item.hint && (
                  <span className={editorClassNames.menuHint}>{item.hint}</span>
                )}
              </button>
            );
          })}
        </Fragment>
      ))}
    </div>
  );
}
