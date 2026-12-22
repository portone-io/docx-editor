// @vitest-environment jsdom
import { baseKeymap } from "prosemirror-commands";
import { undoDepth } from "prosemirror-history";
import { Fragment, type Node as PMNode } from "prosemirror-model";
import {
  AllSelection,
  type Command,
  type EditorState,
  type Selection,
  TextSelection,
} from "prosemirror-state";
import type { EditorView } from "prosemirror-view";
import { afterEach, beforeAll, describe, expect, it } from "vitest";
import { documentXmlOf, makeDocx } from "../__testing__/docx";
import { openComposition } from "../__testing__/editing";
import { importDocx } from "../docx/importDocx";
import type { SessionStore } from "../docx/session";
import { defineClipboardEvent } from "./clipboard/__testing__/clipboardEvent";
import * as commands from "./commands/index";
import {
  createEditorState,
  createEditorView,
  editorStateForSession,
} from "./createEditor";
import { insertPlainText } from "./plainText";
import { docxKeymap } from "./plugins/keymap";

/**
 * An edit over text holding invisible range markers is put beside the same edit over the same text
 * without them. What is left has to read, be formatted and be divided the same, with the caret in
 * the same place, and no range may be left with one of its ends. Which bookmarks go with the text is
 * told in `schema/keptMarkers.test.ts`.
 */

const S = (id: number) => `<w:bookmarkStart w:id="${id}" w:name="b${id}"/>`;
const E = (id: number) => `<w:bookmarkEnd w:id="${id}"/>`;
const run = (text: string, rPr = "<w:b/>") =>
  `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (align: string, ...content: string[]) =>
  `<w:p><w:pPr><w:jc w:val="${align}"/></w:pPr>${content.join("")}</w:p>`;

const MARKER = /<w:(bookmark|perm|moveToRange)(Start|End) [^>]*>/g;

function isMarker(node: PMNode): boolean {
  return node.type.name === "rawInline" && node.attrs.guarded === true;
}

/**
 * The markers the exported file holds without their other end, and the ranges that are no bookmark
 */
function piecesAndFixed(doc: PMNode, session: SessionStore): string[] {
  const open = new Set<string>();
  const pieces: string[] = [];
  for (const [xml] of documentXmlOf(doc, session).matchAll(MARKER)) {
    const id = /w:id="(\d+)"/.exec(xml)?.[1] ?? "";
    if (xml.startsWith("<w:bookmarkStart")) open.add(id);
    else if (!xml.startsWith("<w:bookmarkEnd") || !open.delete(id)) {
      pieces.push(xml);
    }
  }
  return [...pieces, ...open];
}

/** The same content with no marker in it */
function unmarked(node: PMNode): PMNode {
  if (node.isLeaf) return node;
  return node.copy(
    Fragment.fromArray(
      node.children.filter((child) => !isMarker(child)).map(unmarked)
    )
  );
}

/** Where this position stands once the markers are gone */
function unmarkedPos(doc: PMNode, pos: number): number {
  let before = 0;
  doc.descendants((node, at) => {
    if (isMarker(node) && at < pos) before += 1;
    return true;
  });
  return pos - before;
}

function unmarkedSelection(
  doc: PMNode,
  selection: Selection,
  plain: PMNode
): Selection {
  return selection instanceof AllSelection
    ? new AllSelection(plain)
    : TextSelection.create(
        plain,
        unmarkedPos(doc, selection.anchor),
        unmarkedPos(doc, selection.head)
      );
}

let mounted: EditorView[] = [];

beforeAll(defineClipboardEvent);

afterEach(() => {
  for (const view of mounted) view.destroy();
  mounted = [];
});

function mount(state: EditorState): EditorView {
  const view = createEditorView({
    mount: document.createElement("div"),
    state,
    onStateChange: () => undefined,
  });
  // jsdom measures nothing, so a view asked to scroll or to find a text edge has no answer to give
  view.setProps({ handleScrollToSelection: () => true });
  mounted.push(view);
  return view;
}

function clipboardEvent(type: string): Event {
  const event = new Event(type, { bubbles: true, cancelable: true });
  Object.defineProperty(event, "clipboardData", {
    value: { clearData: () => undefined, setData: () => undefined },
  });
  return event;
}

/** One letter typed. What the editor leaves to the browser, jsdom not being one, is put in here */
function type(view: EditorView, letter = "N"): void {
  const before = view.state;
  view.dom.dispatchEvent(
    new KeyboardEvent("keypress", {
      charCode: letter.charCodeAt(0),
      bubbles: true,
      cancelable: true,
    })
  );
  if (view.state === before) insertAtCaret(letter)(view);
}

/** What the browser does with a key the editor leaves to it: one character goes */
function deleteBeside(view: EditorView, key: string): void {
  const { $from, empty, from } = view.state.selection;
  const beside = key === "Backspace" ? $from.nodeBefore : $from.nodeAfter;
  if (!empty || !beside) return;
  const start = key === "Backspace" ? from - 1 : from;
  view.dispatch(
    view.state.tr.delete(start, start + 1).ensureMarks(beside.marks)
  );
}

function press(key: string): (view: EditorView) => void {
  return (view) => {
    const run = (command: Command | undefined) =>
      command?.(view.state, (tr) => view.dispatch(tr)) === true;
    if (!run(docxKeymap[key]) && !run(baseKeymap[key])) deleteBeside(view, key);
  };
}

const perform = (command: Command) => (view: EditorView) => {
  command(view.state, view.dispatch);
};

const insertAtCaret = (text: string) => (view: EditorView) =>
  view.dispatch(view.state.tr.insertText(text));

const GESTURES: readonly (readonly [string, (view: EditorView) => void])[] = [
  ["typing", (view) => type(view)],
  ["Backspace", press("Backspace")],
  ["Delete", press("Delete")],
  ["Enter", press("Enter")],
  ["cut", (view) => view.dom.dispatchEvent(clipboardEvent("cut"))],
  ["opening a composition", openComposition],
  ["a tab", perform(commands.insertTab)],
  ["a line break", perform(commands.insertLineBreak)],
  [
    "text put in by the application",
    (view) => insertPlainText(view, "x\ty\nz"),
  ],
  ["pasting text", (view) => view.pasteText("one line")],
  ["pasting lines", (view) => view.pasteText("one\n\ntwo")],
  [
    "pasting paragraphs",
    (view) =>
      view.pasteHTML(
        '<p style="text-align:right">one</p><p style="text-align:right">two</p>'
      ),
  ],
  [
    "pasting a table",
    (view) => view.pasteHTML("<table><tr><td>a</td><td>b</td></tr></table>"),
  ],
];

/** The commands that say they cannot run over a selection holding nothing but markers */
const SHUT_OVER_MARKERS_ALONE = new Set(["a tab", "a line break"]);

/** What leaves the caret apart from the markers it put back, so the next letter is undone alone */
const STARTS_A_PARAGRAPH = new Set([
  "Enter",
  "pasting paragraphs",
  "pasting a table",
]);

/** Whether a selection that holds something draws as a caret */
function showsCaret({ empty, from, to, $from }: Selection): boolean {
  const { doc } = $from;
  return !empty && unmarkedPos(doc, from) === unmarkedPos(doc, to);
}

const BODIES: Readonly<Record<string, string>> = {
  "an empty pair opening each paragraph":
    p("center", S(1), E(1), run("ab")) +
    p("right", S(2), E(2), run("cd", "<w:i/>")) +
    p("both", run("e")),
  "a pair around each paragraph's text":
    p("center", S(1), run("ab"), E(1)) +
    p("right", S(2), run("cd", "<w:i/>"), E(2)) +
    p("both", run("e")),
  "a pair inside the words and a permission range across paragraphs":
    p("center", run("a"), S(1), run("b"), E(1), run("c")) +
    p(
      "right",
      run("d", "<w:i/>"),
      '<w:permStart w:id="2" w:edGrp="everyone"/>',
      "<w:r><w:t>e</w:t></w:r>"
    ) +
    p("both", run("f"), '<w:permEnd w:id="2"/>'),
  "nested pairs, a moved passage and a paragraph holding nothing else":
    p("center", S(1), S(2), run("a"), E(2), run("b"), E(1)) +
    p("right", S(3), E(3)) +
    p(
      "both",
      '<w:moveToRangeStart w:id="6" w:author="A" w:date="2026-01-01T00:00:00Z" w:name="m"/>',
      run("c"),
      '<w:moveToRangeEnd w:id="6"/>'
    ),
  "paragraphs holding nothing else, whose marks are formatted":
    p("center", run("a")) +
    `<w:p><w:pPr><w:jc w:val="right"/><w:rPr><w:u/></w:rPr></w:pPr>${S(1)}${E(1)}</w:p>` +
    `<w:p><w:pPr><w:rPr><w:u/></w:rPr></w:pPr>${S(2)}<w:r><w:rPr><w:i/></w:rPr></w:r>${E(2)}</w:p>` +
    p("both", run("b", "<w:i/>")),
};

const CELL = (...content: string[]) => `<w:tc>${content.join("")}</w:tc>`;
const TABLE = (...cells: string[]) =>
  '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid>' +
  `<w:tr>${cells.join("")}</w:tr></w:tbl>`;
const GREY = '<w:color w:val="808080"/>';
const CONTROL = (id: number, lock: string, inner: string) =>
  `<w:sdt><w:sdtPr><w:id w:val="${id}"/>${lock}</w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
const HINT = (id: number, text: string) =>
  CONTROL(id, "<w:showingPlcHdr/>", run(text, GREY));
const PERM = (inner: string) =>
  `<w:permStart w:id="7" w:edGrp="everyone"/>${inner}<w:permEnd w:id="7"/>`;
const LOCK = (value: string) => `<w:lock w:val="${value}"/>`;

/** Read inside one cell at a time, since a drag across cells selects them instead of their text */
const IN_CELLS: Readonly<Record<string, string>> = {
  "pairs inside the cells of a table":
    p("both", run("a")) +
    TABLE(
      CELL(
        p("center", S(1), E(1), run("bc")) + p("right", S(2), run("d"), E(2))
      ),
      CELL(p("both", S(3), E(3)))
    ) +
    p("both", S(4), E(4), run("e")),
};

const CONTROLLED: Readonly<Record<string, string>> = {
  "a pair around an open control and its label, and one right before another":
    p("center", S(1), run("a"), CONTROL(1, "", run("bc")), run("d"), E(1)) +
    p("right", S(2), E(2), CONTROL(2, "", run("e")), run("f")),
  "a pair right before a control locked against deletion":
    p(
      "center",
      run("a"),
      S(1),
      E(1),
      CONTROL(1, LOCK("sdtLocked"), run("b") + run("c", "<w:i/>")),
      run("d")
    ) + p("right", S(2), E(2), run("e")),
  "a pair beside a control locked whole":
    p(
      "center",
      S(1),
      E(1),
      run("ab"),
      S(2),
      CONTROL(1, LOCK("sdtContentLocked"), run("c")),
      E(2),
      run("d")
    ) + p("right", run("e")),
  "a pair around a control showing its placeholder, and one before another":
    p(
      "center",
      run("a"),
      S(1),
      CONTROL(1, "<w:rPr><w:u/></w:rPr><w:showingPlcHdr/>", run("bc", GREY)),
      E(1)
    ) +
    p(
      "right",
      run("d", "<w:i/>"),
      S(2),
      E(2),
      CONTROL(2, "<w:showingPlcHdr/>", run("e", GREY)),
      run("f")
    ),
  "pairs around controls, one of them alone in its line":
    p("center", run("a"), S(1), CONTROL(1, "", run("bc")), E(1), run("d")) +
    p("right", S(2), CONTROL(2, "", run("e")), E(2)),
  "a pair behind a control showing its placeholder, right before another":
    p("center", run("a"), HINT(1, "b"), S(1), E(1), HINT(2, "c")) +
    p("right", run("d", "<w:i/>")),
  "a permission range around a placeholder in a control inside another":
    p("center", run("a"), PERM(CONTROL(1, "", HINT(2, "bc")))) +
    p("right", run("d", "<w:i/>")),
  "the same in a control around the paragraph":
    CONTROL(1, "", p("center", PERM(HINT(2, "bc")))) + p("both", run("d")),
  "pairs inside a block control":
    p("both", run("a")) +
    CONTROL(
      1,
      "",
      p("center", S(1), E(1), run("bc")) + p("right", S(2), run("d"), E(2))
    ) +
    p("both", S(3), E(3), run("e")),
};

/** Every caret and every stretch of the document, and the whole of it */
function* selections(doc: PMNode): Generator<Selection> {
  const spots: number[] = [];
  doc.descendants((node, pos) => {
    if (!node.isTextblock) return true;
    for (let at = 0; at <= node.content.size; at += 1) spots.push(pos + 1 + at);
    return false;
  });
  for (const from of spots) {
    for (const to of spots) {
      if (to < from || !staysInCell(doc, from, to)) continue;
      yield TextSelection.create(doc, from, to);
    }
  }
  if (doc.children.every((block) => block.type.name !== "table")) {
    yield new AllSelection(doc);
  }
}

/** Whether the stretch crosses no edge of a cell, which a drag selects by the cell instead */
function staysInCell(doc: PMNode, from: number, to: number): boolean {
  const $from = doc.resolve(from);
  const shared = $from.start($from.sharedDepth(to));
  let crosses = false;
  doc.nodesBetween(from, to, (node, pos) => {
    crosses ||= node.type.name === "tableCell" && pos >= shared;
    return !crosses;
  });
  return !crosses;
}

const XML_ATTRS = ["pPr", "rPr", "sdtPrefix"];

/** A node, its text and the XML it is written with, short enough for a failure to be read from */
function drawn(node: PMNode): string {
  const xml = [node, ...node.marks]
    .flatMap(({ attrs }) => XML_ATTRS.map((name) => attrs[name]))
    .filter((value) => typeof value === "string")
    .map((value) => value.replace(/<\/?w:[pr]Pr>|w:|\/>|"|val=/g, ""));
  const held = node.isText
    ? JSON.stringify(node.text)
    : `${node.type.name}(${node.children.map(drawn).join(" ")})`;
  return `${held}${xml.length > 0 ? `{${xml.join("")}}` : ""}`;
}

/** What a reader is shown: the content less the markers, and where the selection stands in it */
function told({ doc, selection }: EditorState): string {
  const from = unmarkedPos(doc, selection.from);
  const to = unmarkedPos(doc, selection.to);
  return `${from}-${to} ${drawn(unmarked(doc))}`;
}

describe("an edit over text holding range markers", () => {
  describe.each(Object.entries({ ...BODIES, ...CONTROLLED, ...IN_CELLS }))(
    "with %s",
    (_name, body) => {
      const imported = importDocx(makeDocx(body));
      const { session } = imported;
      const opened = editorStateForSession(imported);
      const fixed = piecesAndFixed(opened.doc, session);

      it.each(GESTURES)("%s reads as it would without them", (label, act) => {
        for (const selection of selections(opened.doc)) {
          if (SHUT_OVER_MARKERS_ALONE.has(label) && showsCaret(selection))
            continue;
          const where = `${selection.from}-${selection.to}`;
          const marked = mount(opened.apply(opened.tr.setSelection(selection)));
          const plainState = createEditorState(unmarked(opened.doc));
          const plain = mount(
            plainState.apply(
              plainState.tr.setSelection(
                unmarkedSelection(opened.doc, selection, plainState.doc)
              )
            )
          );
          act(marked);
          act(plain);
          expect(told(marked.state), where).toBe(told(plain.state));
          expect(unmarked(marked.state.doc).eq(plain.state.doc), where).toBe(
            true
          );
          expect(piecesAndFixed(marked.state.doc, session), where).toEqual(
            fixed
          );

          // What is written next, which is where the formatting a deletion leaves behind shows
          type(marked, "Q");
          type(plain, "Q");
          expect(told(marked.state), `${where}, then a letter`).toBe(
            told(plain.state)
          );
          expect(piecesAndFixed(marked.state.doc, session), where).toEqual(
            fixed
          );

          if (!STARTS_A_PARAGRAPH.has(label)) {
            expect(
              undoDepth(marked.state),
              `${where}, steps to undo`
            ).toBeLessThanOrEqual(undoDepth(plain.state));
          }

          const edited = marked.state.doc;
          while (undoDepth(marked.state) > 0) {
            commands.undo(marked.state, marked.dispatch);
          }
          expect(marked.state.doc.eq(opened.doc), `${where}, undone`).toBe(
            true
          );
          while (commands.redo(marked.state, marked.dispatch)) {
            expect(piecesAndFixed(marked.state.doc, session), where).toEqual(
              fixed
            );
          }
          expect(marked.state.doc.eq(edited), `${where}, redone`).toBe(true);
          marked.destroy();
          plain.destroy();
          mounted = [];
        }
      });
    }
  );
});
