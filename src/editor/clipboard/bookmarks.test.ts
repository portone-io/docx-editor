// @vitest-environment jsdom
import type { EditorState } from "prosemirror-state";
import { CellSelection } from "prosemirror-tables";
import type { EditorView } from "prosemirror-view";
import { afterEach, beforeAll, describe, expect, it } from "vitest";
import {
  CONTROL,
  drawnFile,
  drawnState,
  END,
  P,
  START,
  T,
  told,
} from "../../__testing__/bookmarks";
import { commentedDocx, commentedRun } from "../../__testing__/comments";
import { documentXmlOf, makeDocx } from "../../__testing__/docx";
import { posOfText, rangeOfText, select } from "../../__testing__/editing";
import { importDocx } from "../../docx/importDocx";
import { undo } from "../commands/historyCommands";
import { createEditorView, editorStateForSession } from "../createEditor";
import { documentOf } from "../editorDocument";
import { defineClipboardEvent } from "./__testing__/clipboardEvent";

/** A bookmark moves with its text and is never in the document twice (`./normalizers`) */

let view: EditorView | null = null;

beforeAll(defineClipboardEvent);

afterEach(() => {
  view?.destroy();
  view = null;
});

function mount(state: EditorState): EditorView {
  view = createEditorView({
    mount: document.createElement("div"),
    state,
    onStateChange: () => undefined,
  });
  view.setProps({ handleScrollToSelection: () => true });
  return view;
}

function at(on: EditorView, from: number, to = from): void {
  on.updateState(select(on.state, from, to));
}

/** Cuts or copies what is selected and answers with what the clipboard then holds */
function take(on: EditorView, how: "cut" | "copy"): DataTransfer {
  const clipboardData = new DataTransfer();
  Object.defineProperty(clipboardData, "clearData", { value: () => undefined });
  on.dom.dispatchEvent(
    new ClipboardEvent(how, { clipboardData, bubbles: true, cancelable: true })
  );
  return clipboardData;
}

function paste(on: EditorView, clipboardData: DataTransfer): void {
  on.dom.dispatchEvent(
    new ClipboardEvent("paste", {
      clipboardData,
      bubbles: true,
      cancelable: true,
    })
  );
}

/** The bookmarks as the file goes out, which refuses one that lost an end */
function written(on: EditorView): string[] {
  const { session } = documentOf(on.state);
  if (session === null) throw new Error("the state was opened from no file");
  const xml = documentXmlOf(on.state.doc, session);
  return [...xml.matchAll(/<w:bookmark(Start|End) w:id="(\d)"/g)].map(
    ([, side, id]) => `${side} ${id}`
  );
}

const PAIR = ["Start 1", "End 1"];

it.each([
  ["reached over its ends", "ab/|[1cd1]|e"],
  ["reached one of its ends", "ab/[1|cd1]|e"],
  ["stopped beside its ends", "ab/[1|cd|1]e"],
])("moves a bookmark with text cut where the selection %s", (_how, text) => {
  const on = mount(drawnState(text));
  const clipboard = take(on, "cut");
  expect(told(on.state.doc)).toEqual(["ab", "e"]);
  expect(written(on)).toEqual([]);

  at(on, 2);
  paste(on, clipboard);
  expect(told(on.state.doc)).toEqual(["a[1cd1]b", "e"]);
  expect(written(on)).toEqual(PAIR);

  // A second paste is a copy of text the document holds
  at(on, 1);
  paste(on, clipboard);
  expect(told(on.state.doc)).toEqual(["cda[1cd1]b", "e"]);
  expect(written(on)).toEqual(PAIR);
});

it("leaves the bookmark where its text is copied", () => {
  const on = mount(drawnState("ab/|[1cd1]|e"));
  const clipboard = take(on, "copy");
  at(on, 2);
  paste(on, clipboard);

  expect(told(on.state.doc)).toEqual(["acdb", "[1cd1]e"]);
  expect(written(on)).toEqual(PAIR);
});

it("leaves a bookmark cut in part on the rest of its text", () => {
  const on = mount(drawnState("ab/[1c|d1]|e"));
  const clipboard = take(on, "cut");
  at(on, 2);
  paste(on, clipboard);

  expect(told(on.state.doc)).toEqual(["adb", "[1c1]e"]);
  expect(written(on)).toEqual(PAIR);
});

it("leaves an empty bookmark at the edge of what is cut, and moves one inside it", () => {
  const on = mount(drawnState("ab/|[11]c[22]d|e"));
  const clipboard = take(on, "cut");
  at(on, 2);
  paste(on, clipboard);

  expect(told(on.state.doc)).toEqual(["ac[22]db", "[11]e"]);
  expect(written(on)).toEqual(["Start 2", "End 2", ...PAIR]);
});

it("moves the bookmarks of whole lines cut and pasted", () => {
  const on = mount(drawnState("ab/|[1c1]/[2d2]/|e"));
  const clipboard = take(on, "cut");
  at(on, 1);
  paste(on, clipboard);

  expect(told(on.state.doc)).toEqual(["[1c1]", "[2d2]", "ab", "e"]);
  expect(written(on)).toEqual([...PAIR, "Start 2", "End 2"]);
});

it("leaves the bookmark of a line break where a copy of it is pasted", () => {
  const on = mount(drawnState("ab/[1|/|1]e"));
  const clipboard = take(on, "copy");
  at(on, 6);
  paste(on, clipboard);

  expect(on.state.doc.childCount).toBe(4);
  expect(written(on)).toEqual(PAIR);
});

it("does not bring a bookmark back beside itself once the cut is undone", () => {
  const on = mount(drawnState("ab/|[1cd1]|e"));
  const clipboard = take(on, "cut");
  undo(on.state, on.dispatch);
  at(on, 2);
  paste(on, clipboard);

  expect(told(on.state.doc)).toEqual(["acdb", "[1cd1]e"]);
  expect(written(on)).toEqual(PAIR);
});

/** jsdom has neither DragEvent nor DataTransfer, and measures no text to find a drop by */
function drag(on: EditorView, to: number): void {
  const start = new Event("dragstart", { bubbles: true, cancelable: true });
  const drop = new Event("drop", { bubbles: true, cancelable: true });
  const dataTransfer = {
    types: [],
    files: [],
    clearData: () => undefined,
    setData: () => undefined,
    getData: () => "",
  };
  Object.defineProperty(start, "dataTransfer", { value: dataTransfer });
  Object.defineProperty(drop, "dataTransfer", { value: dataTransfer });
  on.posAtCoords = () => ({ pos: to, inside: 0, affinity: 0 });
  on.dom.dispatchEvent(start);
  on.dom.dispatchEvent(drop);
}

it.each([
  ["whole", "ab/[1|cd|1]e", ["a[1cd1]b", "e"]],
  ["in part", "ab/[1c|d|1]e", ["adb", "[1c1]e"]],
  ["not at all, standing empty after it", "ab/|cd|[11]e", ["acdb", "[11]e"]],
])(
  "drags a term into another line, its bookmark taken %s",
  (_how, text, left) => {
    const on = mount(drawnState(text));
    drag(on, 2);

    expect(told(on.state.doc)).toEqual(left);
    expect(written(on)).toEqual(PAIR);

    undo(on.state, on.dispatch);
    expect(told(on.state.doc)).toEqual(told(drawnState(text).doc));
  }
);

const LOCKED = (...inner: string[]) =>
  `<w:sdt><w:sdtPr><w:id w:val="9"/><w:lock w:val="contentLocked"/></w:sdtPr><w:sdtContent>${inner.join("")}</w:sdtContent></w:sdt>`;

/** The document with one word selected */
function holding(word: string, docx: Uint8Array): EditorView {
  const on = mount(editorStateForSession(importDocx(docx)));
  const { from, to } = rangeOfText(on.state.doc, word);
  at(on, from, to);
  return on;
}

const MOVES: [string, (on: EditorView) => void][] = [
  [
    "cut and pasted",
    (on) => {
      const clipboard = take(on, "cut");
      at(on, 2);
      paste(on, clipboard);
    },
  ],
  ["dragged", (on) => drag(on, 2)],
];

it.each(MOVES)(
  "moves a bookmark whose ends stand past a comment's marks when its text is %s",
  (_how, move) => {
    const emptyRun = "<w:r><w:rPr><w:b/></w:rPr><w:t></w:t></w:r>";
    const on = holding(
      "cd",
      commentedDocx(
        P(T("ab")) +
          P(START(1), commentedRun("0", "cd"), emptyRun, END(1), T("e")),
        [{ id: "0", text: "Note", author: "A" }]
      )
    );
    const comments = () => {
      const seen: string[] = [];
      on.state.doc.descendants(({ type: { name } }) => {
        if (name.startsWith("comment")) seen.push(name);
      });
      return seen;
    };
    const before = comments();
    move(on);

    expect(told(on.state.doc)[0]).toBe("a[1cd1]b");
    expect(written(on)).toEqual(PAIR);
    expect(comments()).toEqual(before);
  }
);

it.each(MOVES)(
  "moves a bookmark standing beside locked content when its text is %s",
  (_how, move) => {
    const locked = LOCKED(START(2), T("held"), END(2));
    const on = holding(
      "cd",
      makeDocx(P(T("ab")) + P(START(1), T("cd"), END(1), locked))
    );
    move(on);

    expect(told(on.state.doc)).toEqual(["a[1cd1]b", "[2held2]"]);
    expect(written(on)).toEqual([...PAIR, "Start 2", "End 2"]);
  }
);

describe("a bookmark on a content control", () => {
  /** A bookmark after "ab" in the next line, with "cd" selected, or the bookmark's ends as well */
  function marked(inner: string, past: boolean): EditorView {
    const on = holding(
      "cd",
      makeDocx(P(T("ab")) + P(START(1), inner, END(1), T("e")))
    );
    const { from, to } = on.state.selection;
    if (past) at(on, from - 1, to + 1);
    return on;
  }
  const file = (on: EditorView) => {
    const { session } = documentOf(on.state);
    return session && drawnFile(on.state.doc, session);
  };
  const field = CONTROL(5, T("cd"));

  it.each([
    ["not reached", false],
    ["reached over", true],
  ])("stays when what the control holds is cut, its ends %s", (_how, past) => {
    const on = marked(field, past);
    const clipboard = take(on, "cut");
    expect(file(on)).toBe("ab/[1{}1]e");

    const emptied = on.state;
    paste(on, clipboard);
    expect(file(on)).toBe("ab/[1{cd}1]e");

    on.updateState(emptied);
    at(on, 2);
    paste(on, clipboard);
    expect(file(on)).toBe("a{cd}b/[1{}1]e");
  });

  it("stays on a control alone in its line when text is pasted back into it", () => {
    const on = holding("cd", makeDocx(P(T("ab")) + P(START(1), field, END(1))));
    const clipboard = take(on, "cut");
    paste(on, clipboard);

    expect(file(on)).toBe("ab/[1{cd}1]");
  });

  it.each([
    ["with a control dragged along with its text", field, "a[1{cd}1]b/e"],
    [
      "with controls inside one another",
      CONTROL(4, START(2) + field + END(2)),
      "a[1{[2{cd}2]}1]b/e",
    ],
  ])("moves %s", (_how, inner, left) => {
    for (const past of [false, true]) {
      const on = marked(inner, past && inner === field);
      const before = on.state.doc;
      drag(on, 2);
      expect(file(on)).toBe(left);

      undo(on.state, on.dispatch);
      expect(on.state.doc.eq(before)).toBe(true);
    }
  });

  it("stays on a control holding nothing when the text beside it is dragged away", () => {
    const on = marked(T("cd") + CONTROL(5, ""), false);
    drag(on, 2);

    expect(file(on)).toBe("acdb/[1{}1]e");
  });
});

it("drags a term away from a bookmark that ends in locked content", () => {
  const on = holding(
    "cd",
    makeDocx(P(T("ab")) + P(START(1), T("cd"), LOCKED(END(1), T("held"))))
  );
  drag(on, 2);

  expect(told(on.state.doc)).toEqual(["acdb", "[11]held"]);
  expect(written(on)).toEqual(PAIR);
});

describe("a range with an end beside a row or a cell of a table", () => {
  const cell = (...content: string[]) =>
    `<w:tc>${P(...content.map((it) => (it.startsWith("<") ? it : T(it))))}</w:tc>`;
  const table = (...rows: string[]) =>
    `<w:tbl><w:tblPr/><w:tblGrid>${'<w:gridCol w:w="1000"/>'.repeat(2)}</w:tblGrid>${rows.join("")}</w:tbl>`;
  const row = (...content: string[]) => `<w:tr>${content.join("")}</w:tr>`;
  const plain = row(cell("a"), cell("b"));

  /** This content between two paragraphs, selected from the start of one to the end of the other */
  function holdingTable(held: string): EditorView {
    const body = P(T("above")) + held + P(T("below"));
    const on = mount(
      editorStateForSession(importDocx(makeDocx(P(T("top")) + body)))
    );
    const from = rangeOfText(on.state.doc, "above").from;
    at(on, from, rangeOfText(on.state.doc, "below").to);
    return on;
  }

  const tables = (on: EditorView) =>
    on.state.doc.children.filter(({ type }) => type.name === "table").length;

  const RANGES: [string, (start: string, end: string) => string][] = [
    [
      "a cell's text to the end of its row",
      (start, end) => table(row(cell(start, "a"), cell("b"), end), plain),
    ],
    [
      "one cell to another's text",
      (start, end) => table(row(cell("a"), start, cell("b", end)), plain),
    ],
    [
      "the table's first row to its last cell",
      (start, end) => table(start + plain, row(cell("a"), cell("b"), end)),
    ],
  ];

  it.each(RANGES)("moves from %s with a table that is cut", (_where, held) => {
    const on = holdingTable(held(START(1), END(1)));
    const clipboard = take(on, "cut");
    expect(tables(on)).toBe(0);
    expect(written(on)).toEqual([]);

    at(on, 1);
    paste(on, clipboard);
    expect(tables(on)).toBe(1);
    expect(written(on)).toEqual(PAIR);

    at(on, on.state.doc.content.size - 1);
    paste(on, clipboard);
    expect(tables(on)).toBe(2);
    expect(written(on)).toEqual(PAIR);
  });

  it.each(RANGES)("stays from %s where the table is copied", (_where, held) => {
    const on = holdingTable(held(START(1), END(1)));
    const clipboard = take(on, "copy");
    at(on, 1);
    paste(on, clipboard);

    expect(tables(on)).toBe(2);
    expect(written(on)).toEqual(PAIR);
  });

  it.each(RANGES)(
    "stays from %s where the table's cells are dragged out of it",
    (_where, held) => {
      const on = holdingTable(held(START(1), END(1)));
      const { doc, tr } = on.state;
      const cellAt = (text: string) =>
        doc.resolve(posOfText(doc, text)).before(-1);
      const cells = CellSelection.create(doc, cellAt("a"), cellAt("b"));
      on.updateState(on.state.apply(tr.setSelection(cells)));
      drag(on, 1);

      expect(tables(on)).toBe(2);
      expect(written(on)).toEqual(PAIR);
    }
  );

  it("is not doubled in a copy that holds an editing permission", () => {
    const on = holdingTable(
      table(
        row(
          cell('<w:permStart w:id="7" w:edGrp="everyone"/>', "a"),
          cell("b"),
          '<w:permEnd w:id="7"/>'
        )
      )
    );
    const { session } = documentOf(on.state);
    const clipboard = take(on, "copy");
    at(on, 1);
    paste(on, clipboard);

    expect(tables(on)).toBe(2);
    const xml = session && documentXmlOf(on.state.doc, session);
    expect(xml?.match(/<w:perm(Start|End) /g)).toHaveLength(2);
  });
});
