/**
 * The page the composition tests drive.
 *
 * It mounts one editor over the bytes of a fixture named in the query string and hangs a reading
 * surface off `window` (`./api`). A real IME is driven into it over CDP, so everything the tests
 * assert has to be readable from this one page: the document model, the sheet as drawn, and the
 * composition events the browser fired.
 */

import { Fragment } from "prosemirror-model";
import { TextSelection } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";
import { useEffect, useState } from "react";
import { createRoot } from "react-dom/client";
import { DocxEditor, type DocxEditorMode } from "../../src/DocxEditor";
import type { DocxBytes } from "../../src/docx/importDocx";
import { storyOf, storyText } from "../../src/docx/story";
import { lockSelection } from "../../src/editor/commands/lockCommands";
import type { EditRefusal } from "../../src/editor/editRefusal";
import { isEmptyRun } from "../../src/schema/emptyRuns";
import { lockedMarkOf } from "../../src/schema/locks";
import { isRangeMarker } from "../../src/schema/preservedFragments";
import { storyKey } from "../../src/schema/stories";
import { editorAttributes } from "../../src/styles/classNames";
import "../../src/styles/editor.css";
import type {
  BlockReport,
  CaretBox,
  CompositionCounts,
  DocxHarness,
  InlineControlReport,
  ShownReport,
} from "./api";
import { bookmarkFixture } from "./bookmarkFixture";
import { emptyRunFixture } from "./emptyRunFixture";
import { inlineControlFixture } from "./inlineControlFixture";
import { lockedRowsFixture } from "./lockedRowsFixture";
import { longTableFixture } from "./longTableFixture";
import { notesFixture } from "./notesFixture";
import { tabFixture } from "./tabFixture";
import { tableTabFixture } from "./tableTabFixture";
import { twoSectionsFixture } from "./twoSectionsFixture";

const fixtureUrls = import.meta.glob<string>("../../__fixtures__/*.docx", {
  query: "?url",
  import: "default",
  eager: true,
});

const DEFAULT_FIXTURE = "kitchen-sink";

function fixtureUrl(name: string): string {
  const url = fixtureUrls[`../../__fixtures__/${name}.docx`];
  if (url === undefined) {
    const known = Object.keys(fixtureUrls).join(", ");
    throw new Error(`no such fixture: ${name}. known: ${known}`);
  }
  return url;
}

async function loadFixture(name: string): Promise<DocxBytes> {
  const generated =
    name === "long-table" ||
    name === "tabs" ||
    name === "two-sections" ||
    name === "inline-controls" ||
    name === "locked-rows" ||
    name === "table-tab" ||
    name === "empty-runs" ||
    name === "bookmarks" ||
    name === "bookmarks-removed";
  // The notes document is built over the demo, whose header and footer it keeps
  const fixture =
    name === "notes" ? "demo" : generated ? DEFAULT_FIXTURE : name;
  const response = await fetch(fixtureUrl(fixture));
  const bytes = new Uint8Array(await response.arrayBuffer());
  if (name === "notes") return notesFixture(bytes);
  if (name === "long-table") return longTableFixture(bytes);
  if (name === "tabs") return tabFixture(bytes);
  if (name === "two-sections") return twoSectionsFixture(bytes);
  if (name === "inline-controls") return inlineControlFixture(bytes);
  if (name === "locked-rows") return lockedRowsFixture(bytes);
  if (name === "table-tab") return tableTabFixture(bytes);
  if (name === "empty-runs") return emptyRunFixture(bytes);
  if (name === "bookmarks") return bookmarkFixture(bytes, { marked: true });
  if (name === "bookmarks-removed") {
    return bookmarkFixture(bytes, { marked: false });
  }
  return bytes;
}

function askedFixture(): string {
  const asked = new URLSearchParams(window.location.search).get("fixture");
  return asked ?? DEFAULT_FIXTURE;
}

const HARNESS_AUTHOR = { id: "harness", name: "Harness" };

/** The mode the page asked for through `?mode=`. A template author's editing surface when none */
function askedMode(): DocxEditorMode {
  const asked = new URLSearchParams(window.location.search).get("mode");
  switch (asked) {
    case "readOnly":
      return { kind: "readOnly" };
    case "comment":
      return { kind: "comment", author: HARNESS_AUTHOR };
    default:
      return { kind: "edit", author: HARNESS_AUTHOR, locking: true };
  }
}

function blockStart(view: EditorView, blockIndex: number): number {
  let at = 0;
  view.state.doc.forEach((_node, pos, index) => {
    if (index === blockIndex) at = pos;
  });
  return at;
}

/**
 * The first position text can be typed at inside this block.
 *
 * A paragraph holds text itself, so that is the position just inside it. A block-level content
 * control holds blocks, so the caret goes into the first of them.
 */
function textStart(view: EditorView, blockIndex: number): number {
  const inside = view.state.doc.resolve(blockStart(view, blockIndex) + 1);
  return TextSelection.near(inside, 1).from;
}

function blocks(view: EditorView): BlockReport[] {
  const found: BlockReport[] = [];
  view.state.doc.forEach((node, pos, index) => {
    const dom = view.nodeDOM(pos);
    found.push({
      index,
      pos,
      type: node.type.name,
      docText: node.textBetween(0, node.content.size, "\n", "\n"),
      domText: dom instanceof HTMLElement ? (dom.textContent ?? "") : "",
      marker:
        dom instanceof HTMLElement
          ? dom.getAttribute(editorAttributes.listMarker)
          : null,
    });
  });
  return found;
}

function blockHeight(view: EditorView, blockIndex: number): number {
  const dom = view.nodeDOM(blockStart(view, blockIndex));
  return dom instanceof HTMLElement ? dom.getBoundingClientRect().height : 0;
}

/** The pushed blocks as one string, so a test can watch the decorations stand still or move */
function pushes(view: EditorView): string {
  const pushed = view.dom.querySelectorAll(`[${editorAttributes.pagePush}]`);
  return Array.from(pushed, (element) => {
    const gap =
      element instanceof HTMLElement ? element.style.marginBlockStart : "";
    return `${element.getAttribute(editorAttributes.pagePush)}/${gap}`;
  }).join(",");
}

function pagination(view: EditorView): string {
  const tableSpaces = view.dom.querySelectorAll(
    `[${editorAttributes.tablePageSpace}]`
  );
  return [
    pushes(view),
    Array.from(tableSpaces, (element) => {
      const height = element instanceof HTMLElement ? element.style.height : "";
      return `${element.getAttribute(editorAttributes.tablePageSpace)}/${height}`;
    }).join(","),
  ]
    .filter(Boolean)
    .join(",");
}

/** The spaces opened at the page breaks, so a test can watch them stand still or move */
function spaces(view: EditorView): string {
  const opened = view.dom.querySelectorAll(
    `[${editorAttributes.pageBreakSpace}]`
  );
  return Array.from(opened, (element) => {
    const height = element instanceof HTMLElement ? element.style.height : "";
    return `${element.getAttribute(editorAttributes.pageBreakSpace)}/${height}`;
  }).join(",");
}

function caretBox(view: EditorView): CaretBox {
  const at = view.coordsAtPos(view.state.selection.head);
  return { top: at.top, bottom: at.bottom, left: at.left };
}

/** The position of the first table cell in the document, and the table it belongs to */
function firstCell(view: EditorView): { table: number; cell: number } | null {
  let table: number | null = null;
  let cell: number | null = null;
  view.state.doc.descendants((node, pos) => {
    if (cell !== null) return false;
    if (node.type.spec.tableRole === "table" && table === null) table = pos;
    if (node.type.spec.tableRole === "cell") cell = pos;
    return true;
  });
  return table === null || cell === null ? null : { table, cell };
}

function caretInCell(view: EditorView): string {
  const found = firstCell(view);
  if (!found) throw new Error("the fixture holds no table");
  view.dispatch(
    view.state.tr.setSelection(
      TextSelection.near(view.state.doc.resolve(found.cell + 1))
    )
  );
  view.focus();
  return view.state.doc.nodeAt(found.cell)?.textContent ?? "";
}

function rightClick(view: EditorView): void {
  const at = view.coordsAtPos(view.state.selection.head);
  const node = view.domAtPos(view.state.selection.head).node;
  const element = node instanceof Element ? node : node.parentElement;
  element?.dispatchEvent(
    new MouseEvent("contextmenu", {
      bubbles: true,
      cancelable: true,
      clientX: at.left,
      clientY: at.top,
    })
  );
}

function tableRows(view: EditorView): number {
  const found = firstCell(view);
  return found === null
    ? 0
    : (view.state.doc.nodeAt(found.table)?.childCount ?? 0);
}

function lockedText(view: EditorView): string {
  let text = "";
  view.state.doc.descendants((node) => {
    if (node.isText && lockedMarkOf(node)) text += node.text ?? "";
    return true;
  });
  return text;
}

/** Each inline content control the body holds, by its tag, the text inside and whether it is empty */
function inlineControls(view: EditorView): InlineControlReport[] {
  const found = new Map<string, InlineControlReport>();
  const tagOf = (prefix: unknown) =>
    typeof prefix === "string"
      ? (/<w:tag w:val="([^"]*)"/.exec(prefix)?.[1] ?? "")
      : "";
  view.state.doc.descendants((node) => {
    if (node.type.name === "sdtEmptyInline") {
      const tag = tagOf(node.attrs.sdtPrefix);
      found.set(tag, { tag, text: "", empty: true });
      return true;
    }
    for (const mark of node.marks) {
      if (mark.type.name !== "sdt") continue;
      const tag = tagOf(mark.attrs.sdtPrefix);
      const known = found.get(tag);
      found.set(tag, {
        tag,
        text: (known?.text ?? "") + (node.text ?? ""),
        empty: false,
      });
    }
    return true;
  });
  return [...found.values()];
}

/** How many runs holding no characters the body still holds */
function emptyRunCount(view: EditorView): number {
  let count = 0;
  view.state.doc.descendants((node) => {
    if (isEmptyRun(node)) count += 1;
    return true;
  });
  return count;
}

/** The highlight the run of the first text reading exactly this wears, null for none */
function highlightOf(view: EditorView, needle: string): string | null {
  let highlight: string | null = null;
  let found = false;
  view.state.doc.descendants((node) => {
    if (found || !node.isText || node.text !== needle) return !found;
    found = true;
    const format: unknown = node.marks.find((mark) => mark.type.name === "run")
      ?.attrs.format;
    highlight =
      typeof format === "object" &&
      format !== null &&
      "highlight" in format &&
      typeof format.highlight === "string"
        ? format.highlight
        : null;
    return false;
  });
  if (!found) throw new Error(`text not found: ${needle}`);
  return highlight;
}

/** The node types the first block of one note holds, in order */
function noteOpening(
  view: EditorView,
  kind: "footnote" | "endnote",
  id: string
): string[] {
  const first = storyOf(view.state.doc, storyKey(kind, id))?.firstChild;
  return first === null || first === undefined
    ? []
    : first.children.map((child) => child.type.name);
}

function shown(view: EditorView): ShownReport {
  const { doc, selection } = view.state;
  const markers: string[] = [];
  let from = selection.from;
  let to = selection.to;
  doc.descendants((node, pos) => {
    if (!isRangeMarker(node)) return;
    markers.push(String(node.attrs.xml));
    if (pos < selection.from) from -= node.nodeSize;
    if (pos < selection.to) to -= node.nodeSize;
  });
  const paragraphs = doc.children.map((block) => {
    const runs = Fragment.fromArray(
      block.children.filter((child) => !isRangeMarker(child))
    ).content.map(
      ({ text, type, marks }) =>
        `${text ?? type.name}${marks.map((mark) => mark.attrs.rPr ?? "").join("")}`
    );
    return `${block.attrs.pPr ?? ""}${runs.join("|")}`;
  });
  return { paragraphs, from, to, markers };
}

/** Every edit the editor turned down since the page opened, in the order it did */
const refusals: EditRefusal[] = [];

/** Puts the caret `offset` characters into the first text node reading this */
function caretInText(view: EditorView, needle: string, offset: number): number {
  let at = -1;
  view.state.doc.descendants((node, pos) => {
    const found = node.isText ? (node.text ?? "").indexOf(needle) : -1;
    if (at < 0 && found >= 0) at = pos + found + offset;
    return at < 0;
  });
  if (at < 0) throw new Error(`text not found: ${needle}`);
  view.dispatch(
    view.state.tr.setSelection(TextSelection.create(view.state.doc, at))
  );
  view.focus();
  return at;
}

function install(view: EditorView): void {
  const counts: CompositionCounts = { start: 0, update: 0, end: 0 };
  view.dom.addEventListener("compositionstart", () => {
    counts.start += 1;
  });
  view.dom.addEventListener("compositionupdate", () => {
    counts.update += 1;
  });
  view.dom.addEventListener("compositionend", () => {
    counts.end += 1;
  });

  const harness: DocxHarness = {
    blocks: () => blocks(view),
    text: () =>
      view.state.doc.textBetween(0, view.state.doc.content.size, "\n", "\n"),
    composing: () => view.composing,
    compositions: () => ({ ...counts }),
    pushes: () => pushes(view),
    pagination: () => pagination(view),
    spaces: () => spaces(view),
    caretBox: () => caretBox(view),
    selection: () => ({
      from: view.state.selection.from,
      to: view.state.selection.to,
      anchor: view.state.selection.anchor,
      head: view.state.selection.head,
    }),
    blockHeight: (blockIndex) => blockHeight(view, blockIndex),
    caretAt: (blockIndex, offset) => {
      const at = textStart(view, blockIndex) + offset;
      view.dispatch(
        view.state.tr.setSelection(TextSelection.create(view.state.doc, at))
      );
      view.focus();
      return at;
    },
    selectText: (blockIndex, offset, length) => {
      const from = textStart(view, blockIndex) + offset;
      view.dispatch(
        view.state.tr.setSelection(
          TextSelection.create(view.state.doc, from, from + length)
        )
      );
      // A mouse drag lands the focus on the sheet as it selects; `view.focus` only does so for an
      // editable one, so a shut sheet, which is focusable of itself, is focused directly
      view.focus();
      if (!view.editable) view.dom.focus({ preventScroll: true });
      return from;
    },
    lock: (blockIndex, offset, length) => {
      const from = blockStart(view, blockIndex) + 1 + offset;
      view.dispatch(
        view.state.tr.setSelection(
          TextSelection.create(view.state.doc, from, from + length)
        )
      );
      return lockSelection(view.state, (tr) => view.dispatch(tr));
    },
    caretInCell: () => caretInCell(view),
    caretInText: (needle, offset) => caretInText(view, needle, offset),
    refusals: () => [...refusals],
    rightClick: () => rightClick(view),
    tableRows: () => tableRows(view),
    shown: () => shown(view),
    lockedText: () => lockedText(view),
    inlineControls: () => inlineControls(view),
    emptyRuns: () => emptyRunCount(view),
    highlightOf: (needle) => highlightOf(view, needle),
    noteText: (kind, id) =>
      storyText(storyOf(view.state.doc, storyKey(kind, id))),
    noteOpening: (kind, id) => noteOpening(view, kind, id),
  };

  window.docxHarness = harness;
}

function Harness() {
  const [bytes, setBytes] = useState<DocxBytes | null>(null);

  useEffect(() => {
    let live = true;
    loadFixture(askedFixture()).then((loaded) => {
      if (live) setBytes(loaded);
    });
    return () => {
      live = false;
    };
  }, []);

  if (!bytes) return null;
  return (
    <div data-testid="editor">
      <DocxEditor
        document={bytes}
        renderImportError={(error) => (
          <p data-testid="import-error">{error.code}</p>
        )}
        mode={askedMode()}
        onReady={install}
        onEditRefused={(refusal) => refusals.push(refusal)}
      />
    </div>
  );
}

const root = document.getElementById("root");
if (root) createRoot(root).render(<Harness />);
