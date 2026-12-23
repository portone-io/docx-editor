# Real-browser tests

This suite covers IME composition, focus, keyboard interaction, scrolling, and layout behavior that jsdom cannot verify.

Add a browser test when the behavior depends on a real layout, browser event pipeline, or focus model. Keep detailed cases in the spec and add one summary row below for every top-level spec file.

## Running the suite

Run `pnpm test:e2e` from the package root. The suite uses a locally installed Chrome, runs one worker, starts the Vite harness automatically, and is not part of `pnpm test`.

IME tests drive Chrome's real composition pipeline through CDP `Input.imeSetComposition`. They cover Japanese kana-kanji conversion, Chinese pinyin conversion, and Korean hangul composition.

## Coverage

| File | Coverage |
| --- | --- |
| `composition.spec.ts` | Japanese and Chinese composition, candidate replacement, and plain input |
| `hangulComposition.spec.ts` | Hangul syllable assembly, batchim movement, deletion, locked content, and a composition written over a whole comment |
| `keys.spec.ts` | Enter during an active composition |
| `pageLayout.spec.ts` | Stable page measurement during composition, and per-section paper in the page boundaries and the sheet width |
| `tablePagination.spec.ts` | Long-table row boundaries, repeated headers, and page-gap placement |
| `pageBreak.spec.ts` | Page-break placement, editing, and arrow navigation past the break beside a footnote |
| `lockedContent.spec.ts` | Composition at and inside locked content boundaries |
| `bookmarks.spec.ts` | Bookmarked text edited beside the same text without its bookmarks: triple click, drags within and across paragraphs, and Select All, each typed over, composed over in Hangul, deleted, cut, pasted over, and undone; Backspace and Delete beside a bookmark's end; text dragged elsewhere; one undo for text typed over; letters and Hangul written at every caret position beside a marker; and a bookmark moved by cut and paste |
| `inlineControls.spec.ts` | Writing over everything an inline content control holds after a drag either way, a drag or Shift-click past the end of the line, and a triple click, by typing, hangul composition, and paste, and deleting it all and typing again |
| `emptyRuns.spec.ts` | Highlighted runs with no text drawn as blanks, filling one by a press and typing in a cell, after a label, and inside an open or a locked inline control, Backspace taking one away, and hangul composition into one |
| `lockedRows.spec.ts` | Typing and deleting in a locked table row, the refusal reported to the application, the table menu's explanation, and the lock styling and its custom properties over transparent cell shading |
| `keyboard.spec.ts` | Keyboard-only menus, toolbar navigation, focus return, and link-panel focus |
| `linkCard.spec.ts` | Link-card placement, stability, tab access, and focus return |
| `comments.spec.ts` | Comment composition, anchoring, thread actions, scrolling, and narrow layouts |
| `commentMode.spec.ts` | Commenter commenting, refused typing, and right-click menus by mode |
| `blockControls.spec.ts` | Backspace at the start of a block-level content control, Delete at the end of it, and the caret left where it stood |
| `preservedContent.spec.ts` | Pointer selection and deletion of preserved chips, and protection of complex-field pieces |
| `clipboard.spec.ts` | Rich HTML formatting, tables pasted from another application, web images, plain-text paste, text fallback, and preservation of selections when clipboard content is empty |
| `notesAndPages.spec.ts` | Footnote and endnote placement on the paper, displayed page numbering, and the demo's closing order |
| `notesEditing.spec.ts` | Typing, formatting, and undo inside a footnote and an endnote, hangul composition across a relayout, every gesture that writes in front of the number a note is drawn by and every press that reaches for that place, in both kinds of note, the number kept when a note's text is deleted, Escape and a press on the number returning the caret, and note insertion from the right-click menu and the shortcuts |
| `responsiveLayout.spec.ts` | Pagination and footnote placement held across window widths and zoom levels, the scroll room the scaled paper takes, horizontal scroll, responsive comments, and viewport-contained popovers |
| `tableEditing.spec.ts` | Table-separator editing, pointer-based row resizing, and stable page-boundary previews |
| `tableTab.spec.ts` | Tab in the last cell of a table adding a row and keeping the focus, in the body and in a footnote, the caret after an undo, the refusal a locked table reports, Arrow Down leaving a table, a table grown from its header row breaking across pages, and the ways the focus still leaves |
| `numbering.spec.ts` | Marker-only character formatting and tab, space, and empty suffix spacing |
| `tabs.spec.ts` | Tab insertion, formatting, caret and selection geometry, custom alignment, wrapping, links, and RTL layout |

## Layout

| Path | Role |
| --- | --- |
| `../playwright.config.ts` | Chrome project, single worker, and harness server |
| `harness/` | Vite page that mounts a fixture and exposes a test surface |
| `support/harness.ts` | Accessors for document text, block XML, and page state |
| `support/ime.ts` | CDP composition driver |

## Known limits

- Chrome stalls when `Input.dispatchKeyEvent` is interleaved with `Input.imeSetComposition`, so swallowed IME key events and hangul Backspace keys are represented through composition-buffer changes instead.
- CDP does not produce a `contextmenu` event for the context-menu key or Shift+F10, so the harness raises the same browser event before the test follows the real menu path.
- Chrome loses some native selection extensions when the main thread is busy, so a run of Shift+Arrow presses selects a shorter stretch than it asked for and sometimes nothing at all. A selection a test needs as a precondition is set through `selectText`, which dispatches it in one transaction and then waits for the editor to hold both that selection and the focus.
- Canceling a composition with Escape is not covered yet.
- The suite supplies composed IME buffers rather than deriving them from operating-system keystrokes. It verifies the editor's handling of composition, not the operating system's IME implementation.
