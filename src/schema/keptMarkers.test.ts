// @vitest-environment jsdom
import { deleteSelection } from "prosemirror-commands";
import type { Node as PMNode } from "prosemirror-model";
import { type EditorState, Plugin } from "prosemirror-state";
import { CellSelection, deleteCellSelection } from "prosemirror-tables";
import { describe, expect, it } from "vitest";
import {
  CONTROL,
  drawnFile,
  drawnState,
  END,
  P,
  START,
  T,
  told,
} from "../__testing__/bookmarks";
import { commentedDocx, commentedRun } from "../__testing__/comments";
import { documentXmlOf, makeDocx } from "../__testing__/docx";
import {
  posOfText,
  rangeOfText,
  runCommand,
  select,
} from "../__testing__/editing";
import { importDocx } from "../docx/importDocx";
import { canRunCommand } from "../editor/commands/canRunCommand";
import { redo, undo } from "../editor/commands/historyCommands";
import {
  createEditorState,
  editorStateForSession,
} from "../editor/createEditor";
import { deleteColumn, deleteRow, deleteTable } from "../table";
import { transactionRefusal } from "./guards";
import { isRangeMarker } from "./preservedFragments";

const TABLE = (...rows: string[][]) =>
  '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid>' +
  `${rows.map((cells) => `<w:tr>${cells.map((cell) => `<w:tc>${cell}</w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;

const HEADING = P(START(1), END(1), T("Heading"));
const CLAUSE = P(START(2), T("Clause"), END(2));
const NEXT = P(T("Next"));

function opened(
  body: string,
  consumerPlugins: readonly Plugin[] = []
): EditorState {
  return createEditorState(importDocx(makeDocx(body)).doc, { consumerPlugins });
}

/** The stretch from the start of the paragraph reading one text to the end of one reading another */
function across(state: EditorState, first: string, last = first): EditorState {
  const $from = state.doc.resolve(posOfText(state.doc, first));
  const $to = state.doc.resolve(posOfText(state.doc, last));
  return select(state, $from.start(), $to.end());
}

function without(state: EditorState): EditorState {
  return state.apply(state.tr.deleteSelection());
}

/**
 * What becomes of the markers when text goes, in the shorthand of `told`: `|` stands where the
 * selection starts and ends, and an edit is given with what it leaves.
 */
describe("the bookmarks of text that goes", () => {
  const RULE: readonly [string, string, string, string][] = [
    ["a bookmark whose text goes", "a|[1b1]|c", "ac", "aNc"],
    ["the same with its ends not reached", "a[1|b|1]c", "ac", "aNc"],
    ["the same with one end reached", "a|[1b|1]c", "ac", "aNc"],
    ["a clause and its bookmark", "[1|ab|1]/c", "/c", "N/c"],
    ["a clause and the end of its line", "[1|ab1]/|c", "c", "Nc"],
    ["one losing its first letters", "a|[1b|c1]d", "a[1c1]d", "a[1Nc1]d"],
    ["one losing its last letters", "a[1b|c1]|d", "a[1b1]d", "a[1bN1]d"],
    ["one losing its last letter and more", "a[1b|c1]d|", "a[1b1]", "a[1bN1]"],
    ["one losing letters inside it", "[1a|b|c1]", "[1ac1]", "[1aNc1]"],
    ["one crossing lines, half gone", "a[1b|c/d|e1]", "a[1be1]", "a[1bNe1]"],
    ["one the edit only starts beside", "[1a1]|b|", "[1a1]", "[1a1]N"],
    ["one the edit only ends beside", "|a|[1b1]", "[1b1]", "N[1b1]"],
    ["an empty one opening a clause", "[11]|ab|", "[11]", "[11]N"],
    ["the same reached over", "|[11]ab|", "[11]", "[11]N"],
    ["the same with the line's end", "|[11]ab/|c", "[11]c", "[11]Nc"],
    ["an empty one closing the stretch", "|ab[11]|c", "[11]c", "N[11]c"],
    ["an empty one inside the stretch", "a|b[11]c|d", "ad", "aNd"],
    ["empty ones opening two clauses", "|[11]a/[22]b|", "[11]", "[11]N"],
    [
      "neighbours each losing a part",
      "[1a|b1][2c|d2]",
      "[1a1][2d2]",
      "[1aN1][2d2]",
    ],
    ["nested ones", "[1a|[2b2]|c1]", "[1ac1]", "[1aNc1]"],
    ["everything", "|[11]a/[2b2]/c[33]d|", "[11]", "[11]N"],
  ];

  it.each(RULE)("%s", (_name, before, deleted, typed) => {
    const state = drawnState(before);
    const after = without(state);
    expect(told(after.doc).join("/")).toBe(deleted);

    const over = state.apply(state.tr.insertText("N"));
    expect(told(over.doc).join("/")).toBe(typed);

    for (const edited of [after, over]) {
      let undone = edited;
      undo(edited, (tr) => {
        undone = edited.apply(tr);
      });
      expect(undone.doc.eq(state.doc)).toBe(true);
      redo(undone, (tr) => {
        undone = undone.apply(tr);
      });
      expect(undone.doc.eq(edited.doc)).toBe(true);
    }
  });

  it("keeps a bookmark around letters rewritten at a caret", () => {
    const state = drawnState("a[1b|1]c");
    const composed = state.apply(state.tr.insertText("x", 3, 4));
    expect(told(composed.doc)).toEqual(["a[1x1]c"]);

    // Backspacing the last of them away is a deletion like any other
    expect(told(composed.apply(composed.tr.delete(3, 4)).doc)).toEqual(["ac"]);
  });

  it("writes a file that opens once the bookmark is gone, and once it is back", () => {
    const { doc, session } = importDocx(makeDocx(HEADING + CLAUSE + NEXT));
    const state = across(createEditorState(doc), "Clause");
    const cut = without(state);
    expect(documentXmlOf(cut.doc, session)).toContain(START(1) + END(1));
    expect(documentXmlOf(cut.doc, session)).not.toContain('w:id="2"');

    let undone = cut;
    undo(cut, (tr) => {
      undone = cut.apply(tr);
    });
    expect(documentXmlOf(undone.doc, session)).toBe(
      documentXmlOf(doc, session)
    );
  });

  it("takes a pair standing between paragraphs with all they hold between them", () => {
    const { doc, session } = importDocx(
      makeDocx(NEXT + START(5) + CLAUSE + END(5) + P(T("After")))
    );
    const state = across(createEditorState(doc), "Next", "After");
    const emptied = without(state);

    expect(told(emptied.doc)).toEqual([""]);
    expect(documentXmlOf(emptied.doc, session)).not.toContain("bookmark");
  });

  const MARKED_CELL = P(START(4), T("cell"), END(4));

  it.each([
    ["row", deleteRow, ["c", "d", "Next"]],
    ["column", deleteColumn, ["b", "d", "Next"]],
    ["table", deleteTable, ["Next"]],
  ])("takes the bookmark a deleted %s holds whole", (_what, command, left) => {
    const state = opened(
      TABLE([MARKED_CELL, P(T("b"))], [P(T("c")), P(T("d"))]) + NEXT
    );
    let after = select(state, posOfText(state.doc, "cell"));
    command(after, (tr) => {
      after = after.apply(tr);
    });

    expect(told(after.doc)).toEqual(left);
  });

  it("leaves the end a deleted row held of a bookmark reaching out of it", () => {
    const state = opened(
      TABLE([P(START(4), T("a")), P(T("b"))], [P(T("c"), END(4)), P(T("d"))])
    );
    let after = select(state, posOfText(state.doc, "a"));
    deleteRow(after, (tr) => {
      after = after.apply(tr);
    });

    expect(told(after.doc)).toEqual(["[4c4]", "d"]);
  });

  it.each([
    [
      "takes the bookmark around the text of",
      [MARKED_CELL, P(T("b"))],
      ["", "", "Next"],
    ],
    [
      "leaves a bookmark reaching over the edge of",
      [P(START(4), T("cell")), P(T("b"), END(4))],
      ["[4", "4]", "Next"],
    ],
  ])("%s an emptied cell", (_what, cells, left) => {
    const state = opened(TABLE(cells) + NEXT);
    const cellAt = (text: string) =>
      state.doc.resolve(posOfText(state.doc, text)).before(-1);
    const cellsSelected = state.apply(
      state.tr.setSelection(
        CellSelection.create(state.doc, cellAt("cell"), cellAt("b"))
      )
    );

    expect(told(runCommand(cellsSelected, deleteCellSelection).doc)).toEqual(
      left
    );
  });

  it("takes a bookmark whose ends stand beyond a comment's own marks", () => {
    const body = P(START(4), commentedRun("0", "Clause"), END(4), T("z"));
    const { doc } = importDocx(
      commentedDocx(body, [{ id: "0", text: "Note", author: "A" }])
    );
    const from = posOfText(doc, "Clause") - 1;
    const state = select(createEditorState(doc), from, from + 6);

    expect(told(without(state).doc).join()).not.toMatch(/4/);
  });

  it("takes a bookmark whose text goes in stretches with only a marker between", () => {
    const state = drawnState("x[1a[22]b1]|y");
    const from = posOfText(state.doc, "a") - 1;
    const tr = state.tr.delete(from, from + 1).delete(from + 2, from + 3);

    expect(told(state.apply(tr).doc)).toEqual(["xy"]);
  });
});

/** The stretch from the start of one text to the end of another, and the markers beside it on request */
function reaching(
  { doc }: EditorState,
  first: string,
  last: string,
  past: boolean
): [number, number] {
  let { from } = rangeOfText(doc, first);
  let { to } = rangeOfText(doc, last);
  const marks = (node: PMNode | null) => past && !!node && isRangeMarker(node);
  while (marks(doc.resolve(from).nodeBefore)) from -= 1;
  while (marks(doc.resolve(to).nodeAfter)) to += 1;
  return [from, to];
}

describe("a bookmark that holds a content control", () => {
  const TEMPORARY = "<w:temporary/>";
  const LOCK = (value: string) => `<w:lock w:val="${value}"/>`;
  const around = (...inner: string[]) =>
    P(T("a"), START(1), ...inner, END(1), T("z"));
  const field = CONTROL(5, T("hint"));

  const KEPT: readonly [string, string, string, string, string][] = [
    ["a control", around(field), "hint", "a[1{}1]z", "a[1{N}1]z"],
    [
      "a placeholder",
      around(CONTROL(5, T("hint"), "<w:showingPlcHdr/>")),
      "hint",
      "a[1{}1]z",
      "a[1{N}1]z",
    ],
    [
      "a control on its own in a line",
      P(START(1), field, END(1)),
      "hint",
      "[1{}1]",
      "[1{N}1]",
    ],
    [
      "a control that would go with an edit but for its lock",
      around(CONTROL(5, T("hint"), LOCK("sdtLocked") + TEMPORARY)),
      "hint",
      "a[1{}1]z",
      "a[1{N}1]z",
    ],
    [
      "a control in another",
      around(CONTROL(4, field)),
      "hint",
      "a[1{{}}1]z",
      "a[1{{N}}1]z",
    ],
    [
      "a control in one that goes with an edit",
      around(CONTROL(4, field, TEMPORARY)),
      "hint",
      "a[1{}1]z",
      "a[1{N}1]z",
    ],
    [
      "a control, itself in another",
      P(T("a"), CONTROL(4, START(1) + field + END(1)), T("z")),
      "hint",
      "a{[1{}1]}z",
      "a{[1{N}1]}z",
    ],
    [
      "a control among the text of another",
      P(T("a"), CONTROL(4, T("b") + START(1) + field + END(1) + T("c"))),
      "hint",
      "a{b[1{}1]c}",
      "a{b[1{N}1]c}",
    ],
    [
      "a control beside another",
      around(field, CONTROL(6, T("next"))),
      "hint",
      "a[1{}{next}1]z",
      "a[1{N}{next}1]z",
    ],
    [
      "a control and text",
      around(field, T("text")),
      "text",
      "a[1{hint}1]z",
      "a[1{hint}N1]z",
    ],
    [
      "text and a control holding nothing",
      around(T("text"), CONTROL(5, "")),
      "text",
      "a[1{}1]z",
      "a[1N{}1]z",
    ],
    [
      "a control around a paragraph",
      P(T("a")) + START(1) + CONTROL(5, P(T("hint"))) + END(1) + P(T("z")),
      "hint",
      "a/[1{/}1]z",
      "a/[1{N/}1]z",
    ],
    [
      "a control around a cell",
      TABLE([P(T("a")), P(T("b"))]).replace(
        /<w:tc>.*?<\/w:tc>/,
        `${START(1)}${CONTROL(5, `<w:tc>${P(T("hint"))}</w:tc>`)}${END(1)}`
      ) + P(T("z")),
      "hint",
      "[1{/}1]b/z",
      "[1{N/}1]b/z",
    ],
  ];

  const GONE: readonly [string, string, [string, string], string, string][] = [
    [
      "a control that goes with an edit",
      around(CONTROL(5, T("hint"), TEMPORARY)),
      ["hint", "hint"],
      "az",
      "aNz",
    ],
    [
      "a control whose contents are locked",
      around(CONTROL(5, T("hint"), LOCK("contentLocked"))),
      ["hint", "hint"],
      "az",
      "aNz",
    ],
    [
      "a control deleted with the text beside it",
      around(field, T("text")),
      ["hint", "text"],
      "az",
      "aNz",
    ],
    [
      "controls deleted together",
      around(field, CONTROL(6, T("next"))),
      ["hint", "next"],
      "az",
      "aNz",
    ],
    [
      "a control deleted with the text outside the bookmark",
      P(T("k"), T("a"), START(1), field, END(1), T("z")),
      ["a", "hint"],
      "kz",
      "kNz",
    ],
    [
      "the text inside a control",
      P(T("a"), CONTROL(5, START(1) + T("hint") + END(1)), T("z")),
      ["hint", "hint"],
      "a{}z",
      "a{N}z",
    ],
    [
      "a control deleted with the text around it in another",
      P(T("a"), CONTROL(4, T("b") + START(1) + field + END(1) + T("c"))),
      ["b", "c"],
      "a{}",
      "a{N}",
    ],
  ];

  const EDITS = [
    ...KEPT.map(
      ([name, body, text, ...left]) =>
        [`stays on ${name}`, body, [text, text], ...left] as const
    ),
    ...GONE.map(([name, ...rest]) => [`goes with ${name}`, ...rest] as const),
  ];

  describe.each([
    ["its ends", true],
    ["its text alone", false],
  ])("under a selection reaching over %s", (_reach, past) => {
    it.each(EDITS)("%s", (_name, body, [first, last], deleted, typed) => {
      const imported = importDocx(makeDocx(body));
      const file = ({ doc }: EditorState) => drawnFile(doc, imported.session);
      const opened = editorStateForSession(imported);
      const [from, to] = reaching(opened, first, last, past);
      const state = select(opened, from, to);
      const emptied = without(state);

      expect(file(emptied)).toBe(deleted);
      expect(file(state.apply(state.tr.insertText("N")))).toBe(typed);
      expect(file(emptied.apply(emptied.tr.insertText("N")))).toBe(typed);

      const away = select(opened, opened.doc.content.size - 1);
      expect(file(away.apply(away.tr.delete(from, to)))).toBe(deleted);

      let undone = emptied;
      undo(emptied, (tr) => {
        undone = emptied.apply(tr);
      });
      expect(undone.doc.eq(opened.doc)).toBe(true);
    });
  });
});

describe("a bookmark and the locks beside it", () => {
  const LOCKED = (lock: string, ...inner: string[]) =>
    `<w:sdt><w:sdtPr><w:id w:val="9"/><w:lock w:val="${lock}"/></w:sdtPr><w:sdtContent>${inner.join("")}</w:sdtContent></w:sdt>`;

  /** From the start of one text to the end of another */
  function over(state: EditorState, first: string, last: string): EditorState {
    const from = rangeOfText(state.doc, first).from;
    return select(state, from, rangeOfText(state.doc, last).to);
  }

  it.each([
    ["an empty pair", [T("held"), START(5), END(5)]],
    ["a pair around the text", [START(5), T("held"), END(5)]],
  ])(
    "does not open a control whose contents are locked, holding %s",
    (_what, inner) => {
      const state = opened(
        P(T("a"), LOCKED("contentLocked", ...inner), T("z"))
      );
      const held = over(state, "held", "held");

      expect(transactionRefusal(held.tr.deleteSelection(), held)).toBe("lock");
    }
  );

  it("does not take a control locked against deletion away with its bookmark", () => {
    const state = opened(
      P(T("a"), LOCKED("sdtLocked", START(5), T("held"), END(5)), T("z"))
    );
    const reaching = over(state, "a", "held");
    expect(without(reaching).doc.eq(state.doc)).toBe(true);

    const emptied = without(over(state, "held", "held"));
    expect(emptied.doc.child(0).child(1).type.name).toBe("sdtEmptyInline");
  });

  it("stays where a lock shuts the end it left standing", () => {
    const state = opened(
      P(START(5), T("ab"), LOCKED("contentLocked", END(5), T("held")))
    );

    expect(told(without(over(state, "ab", "ab")).doc)).toEqual(["[55]held"]);
  });

  it("does not go back into locked paragraphs", () => {
    const state = opened(
      P(T("one")) +
        P(START(5), T("two")) +
        TABLE([P(T("in")), P(T("side"))]) +
        LOCKED("sdtContentLocked", P(T("held"))) +
        P(END(5), T("last"))
    );
    const before = state.doc.child(0).nodeSize;
    const after = state.doc.child(1).nodeSize + state.doc.child(2).nodeSize;
    const tr = state.tr.delete(before, before + after);

    expect(told(state.apply(tr).doc)).toEqual(["one", "held", "[55]last"]);
  });
});

describe("the other markers an edit takes away", () => {
  const PERM = (inner: string) =>
    `<w:permStart w:id="1" w:edGrp="everyone"/>${inner}<w:permEnd w:id="1"/>`;

  it("puts back a permission range, around what is written in its place", () => {
    const state = across(opened(P(PERM(T("Clause"))) + NEXT), "Clause");
    const typed = state.apply(state.tr.insertText("New"));

    expect(
      typed.doc.child(0).children.map((node) => node.text ?? node.attrs.element)
    ).toEqual(["permStart", "New", "permEnd"]);
  });

  it("puts one back outside a link that went", () => {
    const link = (...inner: string[]) =>
      `<w:hyperlink w:anchor="x">${inner.join("")}</w:hyperlink>`;
    const state = opened(
      P(T("a"), link(T("b"), START(5)), T("c")) + P(T("d"), END(5))
    );
    const from = posOfText(state.doc, "b") - 1;
    const after = state.apply(state.tr.delete(from, from + 2));
    const marker = after.doc.child(0).child(1);

    expect(told(after.doc)).toEqual(["a[5c", "d5]"]);
    expect(marker.marks).toEqual([]);
  });

  it("puts nothing back a second time when a transaction is applied again", () => {
    const state = across(opened(P(PERM(T("Clause")))), "Clause");
    const tr = state.tr.insertText("New");
    const once = state.apply(tr);

    expect(state.apply(tr).doc.eq(once.doc)).toBe(true);
  });

  it("refuses a deletion holding nothing but markers", () => {
    const state = opened(HEADING);
    const markers = select(state, 1, 3);
    const tr = markers.tr.deleteSelection();

    expect(canRunCommand(deleteSelection, markers)).toBe(false);
    expect(transactionRefusal(tr, markers)).toBe("preserved");
    expect(markers.apply(tr).doc.eq(state.doc)).toBe(true);
  });

  it("refuses a deletion over one end of a pair standing between paragraphs", () => {
    const state = opened(
      NEXT + START(5) + P(T("After")) + CLAUSE + END(5) + P(T("Last"))
    );
    const over = across(state, "Next", "After");

    expect(transactionRefusal(over.tr.deleteSelection(), over)).toBe(
      "preserved"
    );
  });

  it("refuses deleting a bookmarked paragraph whose end the table after it holds", () => {
    const table = TABLE([P(T("a")), P(T("b"))]);
    const state = opened(
      P(START(5), T("Clause")) + table.replace("<w:tr>", `${END(5)}<w:tr>`)
    );

    expect(
      transactionRefusal(state.tr.delete(0, state.doc.child(0).nodeSize), state)
    ).toBe("preserved");
  });

  it("refuses deleting a kept block that holds one end of a bookmark", () => {
    const block = `<w:customXml w:element="x">${P(START(5), T("kept"))}</w:customXml>`;
    const state = opened(NEXT + block + P(T("After"), END(5)));
    const [first, kept] = state.doc.children;
    const at = first.nodeSize;

    expect(
      transactionRefusal(state.tr.delete(at, at + kept.nodeSize), state)
    ).toBe("preserved");
    const over = across(state, "Next", "After");
    expect(transactionRefusal(over.tr.deleteSelection(), over)).toBe(
      "preserved"
    );
  });

  it("refuses deleting a kept element in a line that holds one end of a bookmark", () => {
    const element = `<w:smartTag w:element="x">${START(5)}${T("kept")}</w:smartTag>`;
    const state = opened(P(T("a"), element, T("b"), END(5)));
    const kept = state.doc.nodeAt(2);

    expect(kept?.attrs).toMatchObject({ element: "smartTag", guarded: true });
    expect(kept && isRangeMarker(kept)).toBe(false);
    expect(transactionRefusal(state.tr.delete(2, 3), state)).toBe("preserved");
  });

  it("refuses sweeping one end of a bookmark out of an inline control", () => {
    const state = opened(
      P(
        T("one"),
        START(6),
        `<w:sdt><w:sdtPr><w:id w:val="9"/></w:sdtPr><w:sdtContent>${T("two")}${END(6)}</w:sdtContent></w:sdt>`
      ) + P(T("three"))
    );
    const from = posOfText(state.doc, "two");
    const over = select(state, from + 1, posOfText(state.doc, "three") + 1);

    expect(transactionRefusal(over.tr.deleteSelection(), over)).toBe(
      "preserved"
    );
  });

  it("refuses planting a copy of a marker that still stands", () => {
    const state = opened(CLAUSE + NEXT);
    const marker = state.doc.nodeAt(1);
    if (marker === null) throw new Error("no marker opens the clause");

    expect(
      transactionRefusal(
        state.tr.insert(state.doc.content.size - 1, marker),
        state
      )
    ).toBe("preserved");
  });

  it("reports the lock where a lock and a marker both refuse", () => {
    const state = opened(
      NEXT +
        START(5) +
        P(
          `<w:sdt><w:sdtPr><w:id w:val="9"/><w:lock w:val="sdtContentLocked"/></w:sdtPr><w:sdtContent>${T("After")}</w:sdtContent></w:sdt>`
        ) +
        P(T("Last"), END(5))
    );
    const over = across(state, "Next", "After");

    expect(transactionRefusal(over.tr.deleteSelection(), over)).toBe("lock");
  });
});

describe("the formatting of what is written next", () => {
  it("is that of the text a comment is on, not of the comment's reference", () => {
    const body = P(commentedRun("0", "Clause"), T("next")).replace(
      "<w:commentReference",
      '<w:rPr><w:sz w:val="16"/></w:rPr><w:commentReference'
    );
    const { doc } = importDocx(
      commentedDocx(body, [{ id: "0", text: "Note", author: "A" }])
    );
    const caret = select(createEditorState(doc), posOfText(doc, "next") - 1);
    const typed = caret.apply(caret.tr.insertText("x"));

    expect(
      typed.doc.nodeAt(caret.selection.from)?.marks.map((it) => it.attrs.rPr)
    ).not.toContainEqual(expect.stringContaining("16"));
  });

  it("stays cleared after a deletion no marker stands beside", () => {
    const bold = `<w:r><w:rPr><w:b/></w:rPr><w:t>bold</w:t></w:r>`;
    const state = across(opened(P(bold) + CLAUSE), "bold");

    expect(
      state.apply(state.tr.deleteSelection().setStoredMarks(null)).storedMarks
    ).toBeNull();
  });
});

describe("a plugin of the application's own", () => {
  const over = (plugin: Plugin) =>
    across(opened(HEADING + CLAUSE, [plugin]), "Heading", "Clause");

  it("cannot let the edit through with its markers unsettled", () => {
    // It would turn down a transaction holding nothing but the markers going back in
    const state = over(
      new Plugin({
        filterTransaction: (tr) => !tr.docChanged || tr.doc.textContent !== "",
      })
    );

    expect(told(without(state).doc)).toEqual(told(state.doc));
    expect(told(state.apply(state.tr.insertText("New")).doc)).toEqual([
      "[11]New",
    ]);
  });

  it("is handed the edit with its markers settled to append to", () => {
    const seen: string[][] = [];
    const state = over(
      new Plugin({
        appendTransaction(transactions, _before, after) {
          if (transactions.some((tr) => tr.docChanged)) {
            seen.push(told(after.doc));
          }
          return null;
        },
      })
    );
    state.apply(state.tr.insertText("New"));

    expect(seen).toEqual([["[11]New"]]);
  });
});
