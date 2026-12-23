// @vitest-environment jsdom
import type { EditorState, Transaction } from "prosemirror-state";
import { CellSelection } from "prosemirror-tables";
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  LETTER_SECT_PR,
  makeDocx,
  makeNotesDocx,
  NOTE_BODY,
} from "../../__testing__/docx";
import { posOfText, runCommand, select } from "../../__testing__/editing";
import { exportDocx } from "../../docx/exportDocx";
import { importDocx } from "../../docx/importDocx";
import { serializeParagraph } from "../../docx/serializeParagraph";
import { storyOf, storyText } from "../../docx/story";
import {
  isBoldActive,
  isItalicActive,
  isStrikeActive,
  isUnderlineActive,
} from "../commands/formattingCommands";
import { documentHasLocked, lockSelection } from "../commands/lockCommands";
import { createEditorState, editorStateForSession } from "../createEditor";
import { editRefusal } from "../editRefusal";
import { docxKeymap } from "./keymap";
import { isLinkPanelOpen } from "./linkPanel";
import { requestedNote } from "./noteNavigation";

/** A document of a single paragraph containing nothing but text */
function opened(text: string): EditorState {
  const body = `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  return createEditorState(importDocx(makeDocx(body)).doc);
}

function tableFollowedByParagraph(after = "", following = ""): EditorState {
  const cell = "<w:tc><w:p/></w:tc>";
  const body = `<w:tbl><w:tr>${cell}</w:tr></w:tbl><w:p>${after}</w:p>${following}`;
  return createEditorState(importDocx(makeDocx(body)).doc);
}

describe("Backspace", () => {
  it("does nothing of its own with the caret in the middle of a line", () => {
    expect(docxKeymap.Backspace(select(opened("Body text"), 5, 5))).toBe(false);
  });

  it("does nothing of its own with text selected", () => {
    expect(docxKeymap.Backspace(select(opened("Body text"), 1, 5))).toBe(false);
  });

  it("does nothing of its own right after text was typed", () => {
    const state = select(opened("Body text"), 5, 5);
    const typed = state.apply(state.tr.insertText("x"));
    expect(docxKeymap.Backspace(typed)).toBe(false);
  });

  it("keeps the final empty paragraph after a table", () => {
    const state = tableFollowedByParagraph();
    const caret = select(state, state.doc.content.size - 1);
    let dispatched = false;

    expect(
      docxKeymap.Backspace(caret, () => {
        dispatched = true;
      })
    ).toBe(true);
    expect(dispatched).toBe(false);
    expect(caret.doc.lastChild?.type.name).toBe("paragraph");
  });

  it("keeps an empty paragraph between two tables", () => {
    const followingTable = "<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>";
    const state = tableFollowedByParagraph("", followingTable);
    const paragraphStart = state.doc.child(0).nodeSize + 1;

    expect(docxKeymap.Backspace(select(state, paragraphStart))).toBe(true);
    expect(state.doc.child(1).type.name).toBe("paragraph");
  });

  /**
   * A control lays its blocks down as one sequence exactly as the body does, so the paragraph
   * between two tables inside one keeps them apart the same way (§17.5.2.34).
   */
  it("keeps an empty paragraph between two tables inside a content control", () => {
    const table = "<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>";
    const body =
      `<w:sdt><w:sdtPr><w:id w:val="9"/></w:sdtPr><w:sdtContent>` +
      `${table}<w:p/>${table}` +
      "</w:sdtContent></w:sdt>";
    const state = createEditorState(importDocx(makeDocx(body)).doc);
    const control = state.doc.child(0);
    expect(control.type.name).toBe("sdtBlock");
    const paragraphStart = 1 + control.child(0).nodeSize + 1;

    expect(docxKeymap.Backspace(select(state, paragraphStart))).toBe(true);
    expect(control.child(1).type.name).toBe("paragraph");
  });

  /**
   * A cell's paragraphs are not that sequence, so the base keymap still answers for one. The
   * cell's first paragraph is as far as this can be put to the test: a table inside a cell is
   * preserved as raw XML rather than modelled, so no cell holds a paragraph standing after a table.
   */
  it("leaves the first paragraph inside a table cell to the base keymap", () => {
    const state = tableFollowedByParagraph();
    // Inside the paragraph, which the table, its row and the cell each open a node ahead of
    const cellParagraph = 4;

    expect(docxKeymap.Backspace(select(state, cellParagraph))).toBe(false);
  });

  it("leaves a run with no characters to ProseMirror, which deletes it, rather than passing over it", () => {
    // A control holding nothing is passed over (`editor/inlineControlEdits`); this run is drawn,
    // so the key takes it as it would a character
    const body =
      '<w:p><w:r><w:t xml:space="preserve">Label </w:t></w:r>' +
      '<w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t xml:space="preserve"></w:t></w:r></w:p>';
    const state = createEditorState(importDocx(makeDocx(body)).doc);
    const afterBlank = state.doc.child(0).content.size + 1;
    expect(docxKeymap.Backspace(select(state, afterBlank))).toBe(false);
  });

  it("leaves a non-empty paragraph after a table to the base keymap", () => {
    const state = tableFollowedByParagraph(
      '<w:r><w:t xml:space="preserve">after</w:t></w:r>'
    );
    expect(
      docxKeymap.Backspace(select(state, state.doc.content.size - 1))
    ).toBe(false);
  });
});

describe("formatting shortcuts", () => {
  const shortcuts: ReadonlyArray<
    [key: string, isActive: (state: EditorState) => boolean]
  > = [
    ["Mod-b", isBoldActive],
    ["Mod-i", isItalicActive],
    ["Mod-u", isUnderlineActive],
    ["Mod-Shift-x", isStrikeActive],
  ];

  it.each(shortcuts)(
    "%s turns the formatting on and off again",
    (key, isActive) => {
      const selected = select(opened("abc"), 1, 3);
      const on = runCommand(selected, docxKeymap[key]);
      expect(isActive(on)).toBe(true);
      expect(isActive(runCommand(on, docxKeymap[key]))).toBe(false);
    }
  );
});

/**
 * The lock guard refuses the step a replayed lock is made of, so the binding has to be the
 * editor's own undo, which carries the pass for it (`editor/historyCommands`).
 */
describe("the history shortcuts", () => {
  it("take a lock back and shut it again", () => {
    const locked = runCommand(select(opened("Body text"), 1, 5), lockSelection);
    expect(documentHasLocked(locked.doc)).toBe(true);

    const back = runCommand(locked, docxKeymap["Mod-z"]);
    expect(documentHasLocked(back.doc)).toBe(false);
    expect(
      documentHasLocked(runCommand(back, docxKeymap["Shift-Mod-z"]).doc)
    ).toBe(true);
  });
});

describe("the break shortcuts", () => {
  const brOf = (state: EditorState) =>
    serializeParagraph(state.doc.child(0)).match(/<w:br[^>]*\/>/g) ?? [];

  it("Shift-Enter breaks the line without starting a page", () => {
    const next = runCommand(
      select(opened("abcd"), 3),
      docxKeymap["Shift-Enter"]
    );
    expect(brOf(next)).toEqual(["<w:br/>"]);
  });

  it("Mod-Enter starts the next page", () => {
    const next = runCommand(select(opened("abcd"), 3), docxKeymap["Mod-Enter"]);
    expect(brOf(next)).toEqual(['<w:br w:type="page"/>']);
  });

  // Answering false is what leaves it alone: nothing is dispatched, so there is no break to find
  it.each(["Shift-Enter", "Mod-Enter"])(
    "%s leaves a locked stretch alone and says so",
    (key) => {
      const locked = runCommand(select(opened("abcd"), 1, 5), lockSelection);

      expect(docxKeymap[key](select(locked, 3))).toBe(false);
    }
  );
});

describe("Enter", () => {
  /** A section closed by the paragraph the caret sits in, which is where §17.6.17 puts one */
  const SECT_PR = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>';

  const sectionBreaksIn = (state: EditorState, index: number) =>
    serializeParagraph(state.doc.child(index)).match(/<w:sectPr[ />]/g) ?? [];

  it("leaves the break on the later paragraph at the end of a section", () => {
    const body =
      `<w:p><w:pPr>${SECT_PR}</w:pPr>` +
      '<w:r><w:t xml:space="preserve">abcd</w:t></w:r></w:p>' +
      "<w:p/>";
    const state = createEditorState(importDocx(makeDocx(body)).doc);
    const split = runCommand(select(state, 5), docxKeymap.Enter);

    expect(split.doc.childCount).toBe(3);
    expect(sectionBreaksIn(split, 0)).toEqual([]);
    expect(sectionBreaksIn(split, 1)).toEqual(["<w:sectPr>"]);
  });
});

describe("Tab", () => {
  it("inserts a document tab in an ordinary paragraph", () => {
    const next = runCommand(select(opened("abcd"), 3), docxKeymap.Tab);
    expect(next.doc.child(0).textContent).toBe("ab\tcd");
    expect(serializeParagraph(next.doc.child(0))).toContain("<w:tab/>");
  });

  it("is consumed without inserting a tab when a list cannot move deeper", () => {
    const body =
      '<w:p><w:pPr><w:numPr><w:ilvl w:val="8"/>' +
      '<w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>item</w:t></w:r></w:p>';
    const state = createEditorState(importDocx(makeDocx(body)).doc);
    let dispatched = false;

    expect(
      docxKeymap.Tab(select(state, 2), () => {
        dispatched = true;
      })
    ).toBe(true);
    expect(dispatched).toBe(false);
    expect(state.doc.textContent).toBe("item");
  });
});

describe("Tab in the last cell of a table", () => {
  const cell = (text: string, tcPr = "", pPr = "") =>
    `<w:tc>${tcPr}<w:p>${pPr}<w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
  const row = (...cells: string[]) => `<w:tr>${cells.join("")}</w:tr>`;
  const table = (...rows: string[]) =>
    '<w:tbl><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
    `${rows.join("")}</w:tbl>`;
  const control = (settings: string, content: string) =>
    `<w:sdt><w:sdtPr><w:id w:val="5"/>${settings}</w:sdtPr>` +
    `<w:sdtContent>${content}</w:sdtContent></w:sdt>`;
  const locked = (value: string, content: string) =>
    control(`<w:lock w:val="${value}"/>`, content);

  const firstRow = row(cell("a"), cell("b"));
  const lastRow = row(cell("c"), cell("last"));

  const openedTable = (block: string): EditorState =>
    createEditorState(importDocx(makeDocx(`${block}<w:p/>`)).doc);

  const caretIn = (state: EditorState, text: string) =>
    select(state, posOfText(state.doc, text));

  /** The text of each cell, row by row */
  const rowsOf = (state: EditorState): string[][] => {
    const rows: string[][] = [];
    state.doc.descendants((node) => {
      if (node.type.spec.tableRole !== "row") return true;
      rows.push(node.children.map((child) => child.textContent));
      return false;
    });
    return rows;
  };

  /** The row and the cell the caret stands in */
  const caretCell = ({ selection: { $head } }: EditorState) =>
    $head.depth < 3 ? null : [$head.index(-3), $head.index(-2)];

  const cellPosition = (state: EditorState, text: string) =>
    state.doc.resolve(posOfText(state.doc, text)).before(-1);

  it("adds a row below and puts the caret in its first cell", () => {
    const next = runCommand(
      caretIn(openedTable(table(firstRow, lastRow)), "last"),
      docxKeymap.Tab
    );

    expect(rowsOf(next)).toEqual([
      ["a", "b"],
      ["c", "last"],
      ["", ""],
    ]);
    expect(caretCell(next)).toEqual([2, 0]);
  });

  it("asks for the new row to be scrolled into view", () => {
    const dispatched: Transaction[] = [];
    docxKeymap.Tab(
      caretIn(openedTable(table(firstRow, lastRow)), "last"),
      (tr) => dispatched.push(tr)
    );
    expect(dispatched.map((tr) => tr.scrolledIntoView)).toEqual([true]);
  });

  it("is taken back by one undo, caret included", () => {
    const before = caretIn(openedTable(table(firstRow, lastRow)), "last");
    const back = runCommand(
      runCommand(before, docxKeymap.Tab),
      docxKeymap["Mod-z"]
    );

    expect(back.doc.eq(before.doc)).toBe(true);
    expect(back.selection.eq(before.selection)).toBe(true);
  });

  it("adds the row rather than changing the level of a list paragraph", () => {
    const numbered =
      '<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>';
    const before = caretIn(
      openedTable(table(firstRow, row(cell("c"), cell("last", "", numbered)))),
      "last"
    );
    const next = runCommand(before, docxKeymap.Tab);

    expect(rowsOf(next)).toHaveLength(3);
    expect(next.doc.nodeAt(cellPosition(next, "last"))).toEqual(
      before.doc.nodeAt(cellPosition(before, "last"))
    );
  });

  it("goes through every cell of a table whose last column is merged down first", () => {
    const merged = table(
      row(
        cell("a"),
        cell("tall", '<w:tcPr><w:vMerge w:val="restart"/></w:tcPr>')
      ),
      row(cell("low"), "<w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>")
    );
    const moved = runCommand(
      caretIn(openedTable(merged), "tall"),
      docxKeymap.Tab
    );
    expect(rowsOf(moved)).toEqual([["a", "tall"], ["low"]]);
    expect(caretCell(moved)).toEqual([1, 0]);

    const added = runCommand(moved, docxKeymap.Tab);
    expect(rowsOf(added)).toEqual([["a", "tall"], ["low"], ["", ""]]);
    expect(caretCell(added)).toEqual([2, 0]);
  });

  it("adds one row below a selection of cells reaching the last one", () => {
    const state = openedTable(table(firstRow, lastRow));
    const selected = state.apply(
      state.tr.setSelection(
        CellSelection.create(
          state.doc,
          cellPosition(state, "a"),
          cellPosition(state, "last")
        )
      )
    );
    const next = runCommand(selected, docxKeymap.Tab);

    expect(rowsOf(next)).toEqual([
      ["a", "b"],
      ["c", "last"],
      ["", ""],
    ]);
    expect(caretCell(next)).toEqual([2, 0]);
  });

  it("adds the row outside a control around the last row that can be typed in", () => {
    const next = runCommand(
      caretIn(
        openedTable(table(firstRow, locked("sdtLocked", lastRow))),
        "last"
      ),
      docxKeymap.Tab
    );
    expect(rowsOf(next)).toHaveLength(3);
    expect(next.doc.child(0).child(2).attrs.sdtPrefix).toBeNull();
  });

  it.each([
    [
      "a lock around the table",
      locked("sdtContentLocked", table(firstRow, lastRow)),
    ],
    [
      "a lock around the last row",
      table(firstRow, locked("sdtContentLocked", lastRow)),
    ],
    [
      "a lock around the last cell",
      table(firstRow, row(cell("c"), locked("contentLocked", cell("last")))),
    ],
    [
      "a group around the last cell",
      table(firstRow, row(cell("c"), control("<w:group/>", cell("last")))),
    ],
  ])("takes the key and changes nothing under %s", (_where, block) => {
    const before = caretIn(openedTable(block), "last");
    let after = before;
    const handled = docxKeymap.Tab(before, (tr) => {
      after = before.apply(tr);
    });
    expect(handled).toBe(true);
    expect(after.doc.eq(before.doc)).toBe(true);
    expect(after.selection.eq(before.selection)).toBe(true);
  });

  it("hands over a row a lock refuses, so that the application hears of it", () => {
    const before = caretIn(
      openedTable(locked("sdtContentLocked", table(firstRow, lastRow))),
      "last"
    );
    const dispatched: Transaction[] = [];
    docxKeymap.Tab(before, (tr) => dispatched.push(tr));

    expect(dispatched.map((tr) => editRefusal(tr, before))).toEqual([
      expect.objectContaining({
        reason: "lock",
        controls: [expect.objectContaining({ level: "block", id: 5 })],
      }),
    ]);
  });

  it("adds the row where the last cell opens only inside a control of a later paragraph", () => {
    const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
    const inner =
      '<w:sdt><w:sdtPr><w:id w:val="6"/></w:sdtPr>' +
      `<w:sdtContent>${run("open")}</w:sdtContent></w:sdt>`;
    const grouped = control(
      "<w:group/>",
      `<w:tc><w:p>${run("last")}</w:p><w:p>${run("fixed")}${inner}</w:p></w:tc>`
    );
    const next = runCommand(
      caretIn(openedTable(table(firstRow, row(cell("c"), grouped))), "last"),
      docxKeymap.Tab
    );
    expect(rowsOf(next)).toHaveLength(3);
  });

  it("leaves Shift-Tab in the first cell to the browser", () => {
    expect(
      docxKeymap["Shift-Tab"](
        caretIn(openedTable(table(firstRow, lastRow)), "a")
      )
    ).toBe(false);
  });
});

describe("the link key", () => {
  it("opens the link panel over selected text", () => {
    const opening = runCommand(
      select(opened("abc"), 1, 4),
      docxKeymap["Mod-k"]
    );
    expect(isLinkPanelOpen(opening)).toBe(true);
  });

  // Answering false leaves the key to the browser, which has one of its own on it
  it("does nothing where there is nothing to link", () => {
    expect(docxKeymap["Mod-k"](select(opened("abc"), 2))).toBe(false);
  });

  it("leaves a locked stretch alone and says so", () => {
    const locked = runCommand(select(opened("abcd"), 1, 5), lockSelection);
    expect(docxKeymap["Mod-k"](select(locked, 1, 5))).toBe(false);
  });
});

describe("the note keys by platform", () => {
  afterEach(() => {
    vi.unstubAllGlobals();
    vi.resetModules();
  });

  /** The keymap as a machine of this platform builds it */
  async function keysOn(platform: string) {
    vi.stubGlobal("navigator", { ...navigator, platform });
    vi.resetModules();
    return await import("./keymap");
  }

  it.each([
    ["MacIntel", "Mod-Alt-e", "Mod-Alt-d"],
    ["Win32", "Mod-Alt-d", "Mod-Alt-e"],
  ])(
    "puts the endnote on the key %s leaves to the page",
    async (platform, bound, taken) => {
      const { docxKeymap: keys, NOTE_KEYS } = await keysOn(platform);

      expect(NOTE_KEYS.endnote).toBe(bound);
      expect(Object.keys(keys)).toContain(bound);
      // Cmd+Option+D hides the Dock on a Mac, so a binding there would never be reached
      expect(Object.keys(keys)).not.toContain(taken);
      // The footnote key is free on both
      expect(NOTE_KEYS.footnote).toBe("Mod-Alt-f");
      expect(Object.keys(keys)).toContain("Mod-Alt-f");
    }
  );
});

describe("the note keys", () => {
  it.each([
    ["Mod-Alt-f", "footnote"],
    ["Mod-Alt-d", "endnote"],
  ])("inserts a note on %s and asks for it to open", (pressed, kind) => {
    const state = editorStateForSession(importDocx(makeNotesDocx(NOTE_BODY)));
    const caret = select(state, 1);

    const inserted = runCommand(caret, docxKeymap[pressed]);

    const asked = requestedNote(inserted);
    if (asked === null) throw new Error("no note was asked to open");
    expect(asked.key.startsWith(`${kind}:`)).toBe(true);
    // The note just put in is the one the caret goes to, holding no text yet
    expect(storyText(storyOf(inserted.doc, asked.key))).toBe("");
    expect(storyOf(caret.doc, asked.key)).toBeNull();
  });
});

it("keeps the first blank paragraph after Enter in a section-only body", () => {
  const { doc, session } = importDocx(makeDocx(LETTER_SECT_PR));
  const split = runCommand(createEditorState(doc), docxKeymap.Enter);
  const typed = split.apply(split.tr.insertText("second paragraph"));
  expect(typed.doc.childCount).toBe(2);
  const reopened = importDocx(exportDocx(typed.doc, session)).doc;
  expect(reopened.childCount).toBe(2);
  expect(reopened.child(0).textContent).toBe("");
  expect(reopened.child(1).textContent).toBe("second paragraph");
  expect(reopened.attrs.sectPr).toBe(LETTER_SECT_PR);
});
