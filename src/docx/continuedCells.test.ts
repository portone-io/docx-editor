// @vitest-environment jsdom
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import type { Node as PMNode, Slice } from "prosemirror-model";
import {
  type Command,
  type EditorState,
  NodeSelection,
} from "prosemirror-state";
import { CellSelection, TableMap } from "prosemirror-tables";
import { Transform } from "prosemirror-transform";
import type { EditorView } from "prosemirror-view";
import { beforeEach, describe, expect, it } from "vitest";
import { commentedDocx } from "../__testing__/comments";
import {
  documentXmlOf,
  LETTER_GEOMETRY,
  makeDeclaredDocx,
  makeDocx,
  makeNotesDocx,
} from "../__testing__/docx";
import {
  posOfText,
  rangeOfText,
  runCommand,
  select,
} from "../__testing__/editing";
import { defineClipboardEvent } from "../editor/clipboard/__testing__/clipboardEvent";
import { normalizePasted } from "../editor/clipboard/normalizers";
import {
  addComment,
  addCommentReply,
  removeComment,
  removeCommentReply,
} from "../editor/commands/commentCommands";
import { redo, undo } from "../editor/commands/historyCommands";
import { setFootnoteBody } from "../editor/commands/noteCommands";
import {
  createEditorView,
  editorStateForSession,
} from "../editor/createEditor";
import { editShut, transactionRefusal } from "../schema/guards";
import { storyKey, storyNodeOf } from "../schema/stories";
import {
  addColumnAfter,
  addRowAfter,
  addRowBefore,
  deleteColumn,
  deleteRow,
  mergeCells,
  setCellBackground,
  setCellPadding,
  splitCell,
} from "../table";
import { buildResizeColumnTransaction } from "../table/resize";
import { onlyCommentsChangedBy } from "./commentOnlyChange";
import { compareDocx } from "./compareDocx";
import { exportDocx } from "./exportDocx";
import { importDocx } from "./importDocx";
import { copiedNoteStory } from "./notes/newNote";

/** The first cell continuing the merge, holding everything such a cell can hold of its own */
const FIRST =
  '<w:tc w:id="kept-1"><w:tcPr><w:tcW w:type="dxa" w:w="1000"/><w:vMerge w:val="continue"/>' +
  '<w:tcBorders><w:left w:val="double" w:sz="12" w:space="0" w:color="00FF00"/></w:tcBorders>' +
  '<w:shd w:val="clear" w:color="auto" w:fill="0000FF"/>' +
  '<w:tcMar><w:left w:w="40" w:type="dxa"/></w:tcMar></w:tcPr>' +
  '<w:p w14:paraId="0A0A0A01"><w:pPr><w:spacing w:after="0"/></w:pPr>' +
  "<w:r><w:t>hidden one</w:t></w:r></w:p></w:tc>";

const OPENS = '<w:bookmarkStart w:id="31" w:name="kept"/>';
const CLOSES = '<w:bookmarkEnd w:id="31"/>';

const LAST =
  '<w:tc><w:tcPr><w:tcW w:type="dxa" w:w="1000"/><w:vMerge/>' +
  '<w:tcBorders><w:bottom w:val="single" w:sz="24" w:space="0" w:color="FF0000"/></w:tcBorders></w:tcPr>' +
  '<w:p w14:paraId="0A0A0A02"><w:pPr><w:jc w:val="center"/></w:pPr></w:p></w:tc>';

const START =
  '<w:tc><w:tcPr><w:tcW w:w="1000" w:type="dxa"/><w:vMerge w:val="restart"/>' +
  '<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/></w:tcPr>' +
  "<w:p><w:r><w:t>merged</w:t></w:r></w:p></w:tc>";

const cell = (text: string, width = 1000) =>
  `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr>` +
  `<w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;

/** The cell with these markers standing at the start of its paragraph */
const withInside = (written: string, markers: string) =>
  written.replace("</w:pPr>", `</w:pPr>${markers}`);

const row = (...cells: string[]) => `<w:tr>${cells.join("")}</w:tr>`;

const TABLE =
  '<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid>' +
  row(START, cell("b1"), cell("c1")) +
  row(FIRST, cell("b2"), cell("c2")) +
  row(LAST, cell("b3"), cell("c3")) +
  row(cell("a4"), cell("b4"), cell("c4")) +
  "</w:tbl>";

const BODY = `${TABLE}<w:p><w:r><w:t>after</w:t></w:r></w:p>`;

const withoutIds = (xml: string) => xml.replaceAll(/ w14:paraId="[^"]*"/g, "");

function open(body = BODY) {
  const bytes = makeDeclaredDocx(body);
  const opened = importDocx(bytes);
  return {
    bytes,
    session: opened.session,
    state: editorStateForSession(opened),
  };
}

function typed(state: EditorState, beside: string, text = "!"): EditorState {
  return state.apply(
    state.tr.insertText(text, rangeOfText(state.doc, beside).to)
  );
}

/** Every vertical merge cell a row is written with, from the top */
function mergedColumn(xml: string): string[] {
  return Array.from(xml.matchAll(/<w:tr[ >].*?<\/w:tr>/g), ([written]) => {
    const [first] = /<w:tc[ >].*?<\/w:tc>/.exec(written) ?? [""];
    return first;
  });
}

function count(xml: string, piece: string): number {
  return xml.split(piece).length - 1;
}

/** The state with a block of cells selected, from the cell reading `from` to the one reading `to` */
function selectCells(state: EditorState, from: string, to = from): EditorState {
  const cellAt = (text: string) =>
    state.doc.resolve(posOfText(state.doc, text)).before(3);
  return state.apply(
    state.tr.setSelection(
      CellSelection.create(state.doc, cellAt(from), cellAt(to))
    )
  );
}

function run(state: EditorState, at: string, command: Command): EditorState {
  return runCommand(select(state, posOfText(state.doc, at)), command);
}

function pasteCells(state: EditorState, copied: Slice): EditorState {
  const view = createEditorView({
    mount: document.createElement("div"),
    state,
    onStateChange: () => undefined,
  });
  const taken = view.someProp("handlePaste", (paste) =>
    paste(view, new ClipboardEvent("paste"), copied)
  );
  expect(taken).toBe(true);
  view.destroy();
  return view.state;
}

const COMMENT = { text: "note", author: "Me", authorId: "me" };

function commentOn(state: EditorState, text: string): EditorState {
  return runCommand(state, addComment(COMMENT, rangeOfText(state.doc, text)));
}

describe("a cell that continues a vertical merge", () => {
  it.each<[string, (state: EditorState) => EditorState]>([
    ["another cell is typed in", (state) => typed(state, "b2")],
    ["the merged cell is typed in", (state) => typed(state, "merged")],
    ["a comment is added in the table", (state) => commentOn(state, "c3")],
    [
      "a comment is added in the merged cell",
      (state) => commentOn(state, "merged"),
    ],
    [
      "another cell is formatted",
      (state) => run(state, "b2", setCellBackground("ABCDEF")),
    ],
    ["a row is added above", (state) => run(state, "b1", addRowBefore)],
    ["a row is added below", (state) => run(state, "b4", addRowAfter)],
    ["a row below is deleted", (state) => run(state, "b4", deleteRow)],

    ["another column is deleted", (state) => run(state, "b1", deleteColumn)],
    [
      "another merge is split",
      (state) =>
        runCommand(
          runCommand(selectCells(state, "b1", "b3"), mergeCells),
          splitCell
        ),
    ],
  ])("goes back out as it came in when %s", (_name, edit) => {
    const { state, session } = open();
    const xml = documentXmlOf(edit(state).doc, session);
    expect(count(xml, FIRST)).toBe(1);
    expect(count(xml, LAST)).toBe(1);
    expect(xml.indexOf(FIRST)).toBeLessThan(xml.indexOf(LAST));
  });

  it("follows the width of its column and keeps everything else", () => {
    const { state, session } = open();
    const tr = buildResizeColumnTransaction(
      state,
      { tablePos: 0, col: 0, width: 1500 },
      LETTER_GEOMETRY
    );
    if (!tr) throw new Error("the width did not change");
    const written = mergedColumn(documentXmlOf(state.apply(tr).doc, session));
    expect(written[1]).toBe(
      FIRST.replace(
        '<w:tcW w:type="dxa" w:w="1000"/>',
        '<w:tcW w:w="1500" w:type="dxa"/>'
      )
    );
  });

  it("gives up only width to a column added beside it", () => {
    const { state, session } = open();
    const added = run(state, "c1", addColumnAfter);
    const written = mergedColumn(documentXmlOf(added.doc, session));
    const narrowed = /<w:tcW w:w="(\d+)" w:type="dxa"\/>/.exec(written[1]);
    expect(Number(narrowed?.[1])).toBeLessThan(1000);
    expect(written[1].replace(narrowed?.[0] ?? "", "")).toBe(
      FIRST.replace('<w:tcW w:type="dxa" w:w="1000"/>', "")
    );
  });

  it("comes back with an undo and goes out the same after a redo", () => {
    const { state, session } = open();
    const split = run(state, "merged", splitCell);
    const undone = runCommand(split, undo);
    const xml = documentXmlOf(undone.doc, session);
    expect(mergedColumn(xml).slice(1, 3)).toEqual([FIRST, LAST]);
    expect(documentXmlOf(runCommand(undone, redo).doc, session)).toBe(
      documentXmlOf(split.doc, session)
    );
  });

  it("goes back out as it came in from a footnote", () => {
    const parts = unzipSync(makeNotesDocx());
    parts["word/footnotes.xml"] = strToU8(
      strFromU8(parts["word/footnotes.xml"]).replace(
        "</w:footnote></w:footnotes>",
        `${withoutIds(TABLE)}<w:p/></w:footnote></w:footnotes>`
      )
    );
    const opened = importDocx(zipSync(parts));
    const state = editorStateForSession(opened);
    const story = storyNodeOf(state.doc, storyKey("footnote", "2"));
    if (!story) throw new Error("the footnote was not read");
    const edited = new Transform(story).replaceWith(
      rangeOfText(story, "b2").to,
      rangeOfText(story, "b2").to,
      story.type.schema.text("!")
    ).doc;
    const written = runCommand(state, setFootnoteBody("2", edited));
    const notes = strFromU8(
      unzipSync(exportDocx(written.doc, opened.session))["word/footnotes.xml"]
    );
    expect(notes).toContain(withoutIds(FIRST));
    expect(notes).toContain(withoutIds(LAST));
    expect(notes).toMatch(/b2.*!/);
  });

  it("keeps the cells of two merges standing side by side apart", () => {
    const other = FIRST.replace("hidden one", "hidden beside").replace(
      "0A0A0A01",
      "0A0A0A03"
    );
    const body = BODY.replace(
      cell("b1"),
      START.replace("merged", "b1")
    ).replace(cell("b2"), other);
    const { state, session } = open(body);
    expect(documentXmlOf(typed(state, "c1").doc, session)).toContain(
      FIRST + other
    );
  });

  it("keeps a processing instruction it holds", () => {
    const kept = withInside(FIRST, "<?layout cache?>");
    const { state, session } = open(
      BODY.replace(FIRST, kept) +
        `<w:sdt><w:sdtPr><w:id w:val="7"/></w:sdtPr><w:sdtContent>${withoutIds(TABLE).replace(withoutIds(FIRST), withoutIds(kept))}</w:sdtContent></w:sdt><w:p/>`
    );
    const xml = documentXmlOf(typed(state, "b1").doc, session);
    expect(count(xml, "<?layout cache?>")).toBe(2);
  });

  it("keeps a marker that stood after it in its row", () => {
    const start = '<w:bookmarkStart w:id="3" w:name="across"/>';
    const end = '<w:bookmarkEnd w:id="3"/>';
    const body = BODY.replace(FIRST, FIRST + start).replace(LAST, LAST + end);
    const { state, session } = open(body);
    const xml = documentXmlOf(typed(state, "b2").doc, session);
    expect(xml).toContain(FIRST + start);
    expect(xml).toContain(LAST + end);
  });
});

describe("an edit to the merge itself", () => {
  beforeEach(defineClipboardEvent);

  it("gives a split cell what the merged one showed, and none of the text it hid", () => {
    const { state, session } = open();
    const xml = documentXmlOf(run(state, "merged", splitCell).doc, session);
    expect(xml).not.toContain("hidden one");
    expect(xml).not.toContain("w:vMerge");
    expect(count(xml, 'w:fill="FFFF00"')).toBe(3);
    expect(xml).not.toContain("0A0A0A0");
  });

  it("does not bring a kept cell back when the split cells are merged again", () => {
    const { state, session } = open();
    const split = run(state, "merged", splitCell);
    const doc = split.doc;
    const start = doc.resolve(posOfText(doc, "merged")).before(3);
    const map = TableMap.get(doc.child(0));
    const again = runCommand(
      split.apply(
        split.tr.setSelection(
          CellSelection.create(
            doc,
            start,
            1 + map.positionAt(2, 0, doc.child(0))
          )
        )
      ),
      mergeCells
    );
    const xml = documentXmlOf(again.doc, session);
    expect(xml).not.toContain("hidden one");
    expect(count(xml, "<w:vMerge/>")).toBe(2);
  });

  it("moves the merged cell into the place of the next one when its first row goes", () => {
    const { state, session } = open();
    const written = mergedColumn(
      documentXmlOf(run(state, "b1", deleteRow).doc, session)
    );
    expect(written[0]).toContain("merged");
    expect(written[0]).toContain('<w:vMerge w:val="restart"/>');
    expect(written[1]).toBe(LAST);
    expect(written.join("")).not.toContain("hidden one");
  });

  it.each([
    ["b2", LAST],
    ["b3", FIRST],
  ])("takes only the cell of the row deleted at %s", (at, left) => {
    const { state, session } = open();
    const written = mergedColumn(
      documentXmlOf(run(state, at, deleteRow).doc, session)
    );
    expect(written).toHaveLength(3);
    expect(written[1]).toBe(left);
  });

  it("writes a row put inside the merge from the merged cell", () => {
    const { state, session } = open();
    const written = mergedColumn(
      documentXmlOf(run(state, "b2", addRowAfter).doc, session)
    );
    expect(written[1]).toBe(FIRST);
    expect(written[2]).toContain('w:fill="FFFF00"');
    expect(written[2]).toContain("<w:p/>");
    expect(written[3]).toBe(LAST);
  });

  it("leaves a kept cell in its own row when a paste cuts the merge", () => {
    const { state, session } = open();
    const copied = selectCells(state, "c4").selection.content();
    const at = select(state, posOfText(state.doc, "merged"));
    const xml = documentXmlOf(pasteCells(at, copied).doc, session);
    expect(xml).toContain(`${FIRST}<w:tc>`);
    expect(xml.slice(xml.indexOf(FIRST) + FIRST.length)).toMatch(
      /^<w:tc>.*?b2.*?<\/w:tc>/
    );
    expect(count(xml, FIRST)).toBe(1);
    expect(count(xml, LAST)).toBeLessThanOrEqual(1);
  });

  it("keeps a kept cell's bookmark once when a paste cuts the merge in two", () => {
    const wide = (written: string) =>
      written.replace("<w:tcPr>", '<w:tcPr><w:gridSpan w:val="3"/>');
    const pair =
      '<w:bookmarkStart w:id="3" w:name="held"/><w:bookmarkEnd w:id="3"/>';
    const opening = (columns: number) =>
      `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="1000"/>'.repeat(columns)}</w:tblGrid>`;
    const kept = wide(withInside(FIRST, pair));
    const { state, session } = open(
      `${opening(4)}${row(cell("a0"), cell("b0"), cell("c0"), cell("d0"))}` +
        `${row(wide(START), cell("d1"))}${row(kept, cell("d2"))}` +
        `${row(wide(LAST), cell("d3"))}</w:tbl>` +
        `${opening(1)}${row(cell("x1"))}${row(cell("x2"))}${row(cell("x3"))}</w:tbl><w:p/>`
    );
    const copied = selectCells(state, "x1", "x3").selection.content();
    const pasted = pasteCells(
      select(state, posOfText(state.doc, "b0")),
      copied
    );
    const xml = documentXmlOf(pasted.doc, session);
    expect(count(xml, "hidden one")).toBe(1);
    expect(count(xml, pair)).toBe(1);
  });

  it("follows a merge that spans two columns down to the one left of it", () => {
    const wide = (cell: string) =>
      cell.replace("<w:vMerge", '<w:gridSpan w:val="2"/><w:vMerge');
    const { state, session } = open(
      BODY.replace(START + cell("b1"), wide(START))
        .replace(FIRST + cell("b2"), wide(FIRST))
        .replace(LAST + cell("b3"), wide(LAST))
    );
    const written = mergedColumn(
      documentXmlOf(run(state, "b4", deleteColumn).doc, session)
    );
    expect(written[1]).not.toContain("w:gridSpan");
    expect(written[1]).toContain("hidden one");
    expect(written[2]).not.toContain("w:gridSpan");
    expect(written[2]).toContain('w:color="FF0000"');
  });

  it("widens the kept cells when the merge takes in another column", () => {
    const { state, session } = open();
    const merged = runCommand(selectCells(state, "merged", "b3"), mergeCells);
    const written = mergedColumn(documentXmlOf(merged.doc, session));
    expect(written[1]).toBe(
      FIRST.replace(
        '<w:tcW w:type="dxa" w:w="1000"/>',
        '<w:tcW w:w="2000" w:type="dxa"/><w:gridSpan w:val="2"/>'
      )
    );
    expect(written[2]).toContain('<w:gridSpan w:val="2"/>');
  });

  it("keeps the kept cells when the merge takes in another row", () => {
    const { state, session } = open();
    const merged = runCommand(selectCells(state, "merged", "a4"), mergeCells);
    const written = mergedColumn(documentXmlOf(merged.doc, session));
    expect(written.slice(1, 3)).toEqual([FIRST, LAST]);
    expect(written[3]).toContain("<w:vMerge/>");
  });

  it("formats the kept cells along with the merged one, leaving the rest of each alone", () => {
    const { state, session } = open();
    const filled = run(state, "merged", setCellBackground("ABCDEF"));
    const written = mergedColumn(documentXmlOf(filled.doc, session));
    expect(written[1]).toBe(FIRST.replace("0000FF", "ABCDEF"));
    expect(written[2]).toContain('w:fill="ABCDEF"');
    expect(written[2]).toContain('w:color="FF0000"');
  });

  it("applies a format the merged cell already has to a kept cell that has another", () => {
    const { state, session } = open();
    const filled = run(state, "merged", setCellBackground("FFFF00"));
    const written = mergedColumn(documentXmlOf(filled.doc, session));
    expect(written[1]).toBe(FIRST.replace("0000FF", "FFFF00"));
  });

  it("replaces the padding a kept cell had of its own", () => {
    const { state, session } = open();
    const padded = run(
      state,
      "merged",
      setCellPadding({ top: 10, right: 20, bottom: 30, left: 50 })
    );
    const written = mergedColumn(documentXmlOf(padded.doc, session));
    expect(written[1]).not.toContain('w:w="40"');
    expect(written[1]).toContain('w:fill="0000FF"');
  });
});

describe("a row an edit leaves without a cell beside a kept cell", () => {
  const held = (name: string, markers = "") =>
    withoutIds(withInside(LAST, markers)).replace(
      "</w:pPr>",
      `</w:pPr><w:r><w:t>${name}</w:t></w:r>`
    );
  const names = ["two", "three", "four", "five"];
  const besides = names.map((name) => held(`beside ${name}`));
  /** A merge down each edge of five rows, holding these cells, and what stands between them */
  const tall = (
    kept: readonly string[],
    between: readonly string[] = [1, 2, 3, 4, 5].map((at) => cell(`b${at}`))
  ) => {
    const [first = "", ...below] = between;
    return (
      TABLE.slice(0, TABLE.indexOf("<w:tr>")) +
      row(START, first, START.replace("merged", "beside")) +
      kept.map((each, at) => row(each, below[at], besides[at])).join("") +
      `</w:tbl><w:p><w:r><w:t>after</w:t></w:r></w:p>`
    );
  };

  /** The same with a column between them whose deletion leaves the rows of three and four bare */
  const beforeDeletion = (kept: readonly string[]) =>
    tall(kept, [
      cell("b1") + cell("d1"),
      cell("b2") + START.replace("merged", "d2"),
      cell("b3") + held("d three"),
      cell("b4") + held("d four"),
      cell("b5") + cell("d5"),
    ]).replace("<w:gridCol", '<w:gridCol w:w="1000"/><w:gridCol');

  function expectMiddleRowsGone(
    state: EditorState,
    edited: EditorState,
    session: ReturnType<typeof open>["session"]
  ): string {
    const xml = documentXmlOf(edited.doc, session);
    expect(
      Array.from(xml.matchAll(/<w:tr[ >].*?<\/w:tr>/g), ([written]) =>
        names.filter(
          (name) =>
            written.includes(held(name)) &&
            written.includes(held(`beside ${name}`))
        )
      )
    ).toEqual([[], ["two"], ["five"]]);
    const [table] = importDocx(exportDocx(edited.doc, session)).doc.children;
    expect(table.type.name).toBe("table");
    const undone = runCommand(edited, undo);
    expect(undone.doc.eq(state.doc)).toBe(true);
    expect(documentXmlOf(undone.doc, session)).toContain(held("three"));
    return xml;
  }

  it("goes with the cells it held after a merge, and leaves the others in their rows", () => {
    const { state, session } = open(tall(names.map((name) => held(name))));
    const merged = runCommand(selectCells(state, "b2", "b4"), mergeCells);
    const xml = expectMiddleRowsGone(state, merged, session);
    expect(count(xml, "<w:vMerge/>")).toBe(4);
  });

  it("goes with the cells it held after its column is deleted, and leaves the others in their rows", () => {
    const body = beforeDeletion(names.map((name) => held(name)));
    const { state, session } = open(body);
    const deleted = run(state, "b2", deleteColumn);
    const xml = expectMiddleRowsGone(state, deleted, session);
    expect(count(xml, "<w:vMerge/>")).toBe(4);
    expect(xml).not.toContain("d three");
  });

  it("stays where it holds one end of a bookmark", () => {
    const start = '<w:bookmarkStart w:id="5" w:name="out"/>';
    const end = '<w:bookmarkEnd w:id="5"/>';
    const reaching = [
      held("two"),
      held("three", start),
      held("four"),
      held("five", end),
    ];
    const { state } = open(tall(reaching));
    expect(mergeCells(selectCells(state, "b2", "b4"))).toBe(false);
    expect(mergeCells(selectCells(state, "b4", "b5"))).toBe(false);
    expect(mergeCells(selectCells(state, "b2", "b5"))).toBe(true);

    const canDelete = (kept: readonly string[]) => {
      const opened = open(beforeDeletion(kept)).state;
      return deleteColumn(select(opened, posOfText(opened.doc, "b2")));
    };
    expect(canDelete(reaching)).toBe(false);
    expect(
      canDelete([
        held("two"),
        held("three", start),
        held("four", end),
        held("five"),
      ])
    ).toBe(true);
  });
});

describe("a range marker inside a kept cell", () => {
  const OPEN = '<w:bookmarkStart w:id="5" w:name="inside"/>';
  const CLOSE = '<w:bookmarkEnd w:id="5"/>';
  const wholeTableIn = (state: EditorState) => {
    const at = state.doc.resolve(posOfText(state.doc, "merged")).before(1);
    const size = state.doc.nodeAt(at)?.nodeSize ?? 0;
    return { kind: "replace", from: at, to: at + size } as const;
  };

  it("goes with the cell when the whole range stands in it", () => {
    const body = BODY.replace(FIRST, withInside(FIRST, OPEN + CLOSE));
    const { state, session } = open(body);
    const kept = documentXmlOf(typed(state, "b1").doc, session);
    expect(count(kept, OPEN + CLOSE)).toBe(1);
    const xml = documentXmlOf(run(state, "b2", deleteRow).doc, session);
    expect(xml).not.toContain("bookmark");
  });

  it("lets an edit through that takes both ends away in two cells", () => {
    const body = BODY.replace(FIRST, withInside(FIRST, OPEN)).replace(
      LAST,
      withInside(LAST, CLOSE)
    );
    const { state, session } = open(body);
    expect(editShut(state, wholeTableIn(state))).toBe(false);
    for (const edited of [
      run(state, "merged", splitCell),
      run(state, "merged", deleteColumn),
      runCommand(selectCells(state, "b2", "b3"), deleteRow),
    ]) {
      expect(documentXmlOf(edited.doc, session)).not.toContain("bookmark");
    }
    expect(deleteRow(select(state, posOfText(state.doc, "b2")))).toBe(false);
    expect(deleteRow(select(state, posOfText(state.doc, "b3")))).toBe(false);
  });

  it.each([
    ["in it", withInside(FIRST, OPEN)],
    ["right after it", FIRST + OPEN],
  ])(
    "holds its row in place when the range starts %s and ends outside",
    (_name, first) => {
      const body = BODY.replace(FIRST, first).replace(
        "<w:t>after</w:t></w:r>",
        `<w:t>after</w:t></w:r>${CLOSE}`
      );
      const { state, session } = open(body);
      const at = (text: string) => select(state, posOfText(state.doc, text));
      expect(deleteRow(at("b2"))).toBe(false);
      expect(splitCell(at("merged"))).toBe(false);
      expect(deleteRow(at("b3"))).toBe(true);
      expect(editShut(state, wholeTableIn(state))).toBe(true);
      expect(documentXmlOf(typed(state, "b2").doc, session)).toContain(first);
    }
  );
});

describe("a bookmark from a kept cell to text on the page", () => {
  const body = BODY.replace(
    FIRST,
    withInside(FIRST, '<w:bookmarkStart w:id="5" w:name="out"/>')
  ).replace(
    "<w:t>b2</w:t></w:r>",
    '<w:t>b2</w:t></w:r><w:bookmarkEnd w:id="5"/>'
  );

  it("goes with its row, which holds all of it", () => {
    const { state, session } = open(body);
    const xml = documentXmlOf(run(state, "b2", deleteRow).doc, session);
    expect(xml).not.toContain("bookmark");
    expect(xml).not.toContain("hidden one");
  });

  it("keeps the merge from being split and its column from being deleted", () => {
    const { state } = open(body);
    const merged = select(state, posOfText(state.doc, "merged"));
    expect(splitCell(merged)).toBe(false);
    expect(deleteColumn(merged)).toBe(false);
  });

  it("stays on the rest when the text before its end is deleted", () => {
    const { state, session } = open(
      body.replace("<w:t>b2</w:t>", "<w:t>b2 rest</w:t>")
    );
    const { from, to } = rangeOfText(state.doc, "b2 ");
    const cut = state.apply(state.tr.delete(from, to));
    expect(count(documentXmlOf(cut.doc, session), "bookmarkEnd")).toBe(1);
    expect(count(documentXmlOf(cut.doc, session), "bookmarkStart")).toBe(1);
  });
});

it("a bookmark ending in a kept cell keeps its row from going with the text around it", () => {
  const { state } = open(
    BODY.replace(
      "<w:r><w:t>b1</w:t>",
      '<w:bookmarkStart w:id="5" w:name="in"/><w:r><w:t>b1</w:t>'
    ).replace(FIRST, withInside(FIRST, '<w:bookmarkEnd w:id="5"/>'))
  );
  const from = posOfText(state.doc, "b1") + 1;
  const reaching = select(state, from, posOfText(state.doc, "after"));
  const tr = reaching.tr.deleteSelection();
  expect(tr.doc.childCount).toBeLessThan(state.doc.childCount);
  expect(transactionRefusal(tr, reaching)).toBe("preserved");
});

it("a bookmark ending in a kept cell stays on the table when the text above it is deleted", () => {
  const { state, session } = open(
    `<w:p><w:bookmarkStart w:id="5" w:name="in"/><w:r><w:t>above</w:t></w:r></w:p>${BODY.replace(
      LAST,
      withInside(LAST, '<w:bookmarkEnd w:id="5"/>')
    )}`
  );
  const { from, to } = rangeOfText(state.doc, "above");
  const cut = state.apply(state.tr.delete(from - 1, to));
  expect(cut.doc.textContent).not.toContain("above");
  const xml = documentXmlOf(cut.doc, session);
  expect(xml.indexOf("bookmarkStart")).toBeLessThan(xml.indexOf("<w:tbl>"));
  expect(count(xml, '<w:bookmarkEnd w:id="5"/>')).toBe(1);
});

describe("a comment reaching into a kept cell", () => {
  const HIDDEN_END =
    '<w:commentRangeEnd w:id="3"/><w:r><w:commentReference w:id="3"/></w:r>';
  const ENTRIES = [{ id: "3", text: "note", author: "Someone" }];
  const body = (first = withInside(FIRST, HIDDEN_END)) =>
    withoutIds(
      BODY.replace(FIRST, first).replace(
        "<w:p><w:r><w:t>merged</w:t></w:r></w:p>",
        `<w:p><w:commentRangeStart w:id="3"/><w:r><w:t>merged</w:t></w:r><w:r><w:commentReference w:id="3"/></w:r></w:p>`
      )
    );
  const opened = (markup = body()) => {
    const bytes = commentedDocx(markup, ENTRIES);
    const read = importDocx(bytes);
    return {
      bytes,
      session: read.session,
      state: editorStateForSession(read),
    };
  };

  it("does not hold the merge together", () => {
    const { state, session } = opened();
    const xml = documentXmlOf(run(state, "merged", splitCell).doc, session);
    expect(xml).not.toContain("hidden one");
  });

  it("leaves nothing of itself there once deleted", () => {
    const { bytes, state, session } = opened();
    const removed = runCommand(state, removeComment("3"));
    const xml = documentXmlOf(removed.doc, session);
    expect(xml).toContain("hidden one");
    expect(xml).not.toContain("comment");
    expect(
      onlyCommentsChangedBy(bytes, exportDocx(removed.doc, session), "me")
    ).toEqual({ ok: true });
    expect(documentXmlOf(runCommand(removed, undo).doc, session)).toContain(
      HIDDEN_END
    );
  });

  it("leaves nothing of a deleted reply there either", () => {
    const { state, session } = opened();
    const answered = runCommand(
      state,
      addCommentReply("3", { text: "answer", author: "Me" })
    );
    const parts = unzipSync(exportDocx(answered.doc, session));
    const replyEnd = '<w:commentRangeEnd w:id="4"/>';
    parts["word/document.xml"] = strToU8(
      strFromU8(parts["word/document.xml"]).replace(
        HIDDEN_END,
        HIDDEN_END + replyEnd
      )
    );
    const bytes = zipSync(parts);
    const read = importDocx(bytes);
    const removed = runCommand(
      editorStateForSession(read),
      removeCommentReply("3", "4")
    );
    const xml = documentXmlOf(removed.doc, read.session);
    expect(xml).not.toContain(replyEnd);
    expect(xml).toContain(HIDDEN_END);
    expect(
      onlyCommentsChangedBy(bytes, exportDocx(removed.doc, read.session), "me")
    ).toEqual({ ok: true });
  });

  it("leaves a tag that closes itself beside it as it was", () => {
    const inserted = (inside: string) =>
      `<w:ins w:id="8" w:author="Someone"><w:ins w:id="9" w:author="Someone"/>${inside}</w:ins>`;
    const { state, session } = opened(
      body(withInside(FIRST, inserted('<w:commentRangeEnd w:id="3"/>')))
    );
    const removed = runCommand(state, removeComment("3"));
    expect(documentXmlOf(removed.doc, session)).toContain(inserted(""));
  });

  it("is compared in a time that follows the length of the cell", () => {
    const markers = Array.from(
      { length: 400 },
      (_, id) => `<w:r><w:commentReference w:id="${id + 10}"/></w:r>`
    ).join("");
    const { bytes, state, session } = opened(body(withInside(FIRST, markers)));
    const submitted = exportDocx(typed(state, "c4", "").doc, session);
    const started = performance.now();
    expect(onlyCommentsChangedBy(bytes, submitted, "me")).toEqual({ ok: true });
    expect(performance.now() - started).toBeLessThan(2000);
  });

  it.each([
    ["was taken out", "<w:r/>"],
    [
      "was moved",
      '<w:r><w:commentReference w:id="3"/></w:r><w:commentRangeEnd w:id="3"/>',
    ],
    [
      "was given text of its own",
      HIDDEN_END.replace(
        '<w:commentRangeEnd w:id="3"/>',
        '<w:commentRangeEnd w:id="3"><w:r><w:t>text</w:t></w:r></w:commentRangeEnd>'
      ),
    ],
    ["was given to another comment", HIDDEN_END.replaceAll('"3"', '"4"')],
  ])("is not the reader's to change: its marker %s", (_name, markers) => {
    const { bytes } = opened();
    const changed = opened(body(withInside(FIRST, markers)));
    const submitted = exportDocx(
      typed(changed.state, "c4", "").doc,
      changed.session
    );
    expect(onlyCommentsChangedBy(bytes, submitted, "me")).toEqual({
      ok: false,
      reason: "comment-not-owned",
    });
  });
});

describe("a merge copied or moved", () => {
  beforeEach(defineClipboardEvent);

  function openView(body = BODY): {
    view: EditorView;
    session: ReturnType<typeof open>["session"];
  } {
    const { state, session } = open(body);
    const view = createEditorView({
      mount: document.createElement("div"),
      state,
      onStateChange: () => undefined,
    });
    return { view, session };
  }

  function drop(view: EditorView, pos: number, move: boolean): void {
    view.dragging = { slice: view.state.selection.content(), move };
    view.posAtCoords = () => ({ pos, inside: -1, affinity: 0 });
    const event = new Event("drop", { bubbles: true, cancelable: true });
    Object.defineProperty(event, "dataTransfer", {
      value: { types: [], files: [], getData: () => "" },
    });
    Object.defineProperty(event, "altKey", { value: !move });
    Object.defineProperty(event, "ctrlKey", { value: !move });
    view.dom.dispatchEvent(event);
  }

  const paragraph = (text: string) =>
    `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
  const AMONG_TEXT =
    paragraph("before") + BODY + paragraph("middle") + paragraph("last");

  const selectAcrossTable = (view: EditorView) =>
    view.updateState(
      select(
        view.state,
        rangeOfText(view.state.doc, "before").from + 2,
        rangeOfText(view.state.doc, "after").to - 2
      )
    );

  const wholeTable = (view: EditorView) =>
    view.dispatch(
      view.state.tr.setSelection(
        NodeSelection.create(
          view.state.doc,
          view.state.doc.resolve(posOfText(view.state.doc, "merged")).before(1)
        )
      )
    );

  const names = (doc: PMNode) => doc.children.map((node) => node.type.name);

  it("writes a pasted copy of the table with cells of its own", () => {
    const { view, session } = openView(AMONG_TEXT);
    wholeTable(view);
    const { dom } = view.serializeForClipboard(view.state.selection.content());
    view.dispatch(view.state.tr.setSelection(select(view.state, 1).selection));
    view.pasteHTML(dom.innerHTML);
    const xml = documentXmlOf(view.state.doc, session);
    expect(count(xml, "<w:tbl>")).toBe(2);
    expect(count(xml, FIRST)).toBe(1);
    expect(count(xml, "0A0A0A01")).toBe(1);
    expect(xml.indexOf(FIRST)).toBeGreaterThan(xml.indexOf("</w:tbl>"));
    view.destroy();
  });

  it("carries the kept cells with a table dragged whole", () => {
    const { view, session } = openView(AMONG_TEXT);
    selectAcrossTable(view);
    drop(view, view.state.doc.content.size, true);
    expect(names(view.state.doc).filter((name) => name === "table")).toEqual([
      "table",
    ]);
    const xml = documentXmlOf(view.state.doc, session);
    expect(xml.indexOf("last")).toBeLessThan(xml.indexOf("<w:tbl>"));
    expect(count(xml, FIRST)).toBe(1);
    expect(count(xml, LAST)).toBe(1);
    view.destroy();
  });

  it.each([
    ["a kept cell", BODY.replace(FIRST, withInside(FIRST, OPENS))],
    ["a row", BODY.replace("<w:tr>", `<w:tr>${OPENS}`)],
  ])(
    "carries a bookmark from %s to text in a table dragged whole",
    (_from, body) => {
      const { view, session } = openView(
        paragraph("before") +
          body.replace("<w:t>b4</w:t></w:r>", `<w:t>b4</w:t></w:r>${CLOSES}`) +
          paragraph("middle") +
          paragraph("last")
      );
      selectAcrossTable(view);
      drop(view, view.state.doc.content.size, true);
      const xml = documentXmlOf(view.state.doc, session);
      expect(xml.indexOf("last")).toBeLessThan(xml.indexOf("<w:tbl>"));
      expect(count(xml, OPENS)).toBe(1);
      expect(count(xml, `<w:t>b4</w:t></w:r>${CLOSES}`)).toBe(1);
      view.destroy();
    }
  );

  it("leaves the kept cells with the original when a copy is dragged out", () => {
    const { view, session } = openView(AMONG_TEXT);
    selectAcrossTable(view);
    drop(view, 1, false);
    const xml = documentXmlOf(view.state.doc, session);
    expect(count(xml, "<w:tbl>")).toBe(2);
    expect(count(xml, FIRST)).toBe(1);
    expect(xml.indexOf(FIRST)).toBeGreaterThan(xml.indexOf("</w:tbl>"));
    view.destroy();
  });

  it("leaves the kept cells in the table when its cells are dragged out of it", () => {
    const { view, session } = openView(AMONG_TEXT);
    wholeTable(view);
    drop(view, 1, true);
    const xml = documentXmlOf(view.state.doc, session);
    expect(count(xml, "<w:tbl>")).toBe(2);
    expect(count(xml, FIRST)).toBe(1);
    expect(xml.indexOf(FIRST)).toBeGreaterThan(xml.indexOf("</w:tbl>"));
    view.destroy();
  });

  it("carries the kept cells with a table dragged inside a block control", () => {
    const { view, session } = openView(
      `<w:sdt><w:sdtPr><w:id w:val="7"/></w:sdtPr><w:sdtContent>${paragraph("before")}${BODY}</w:sdtContent></w:sdt>${paragraph("last")}`
    );
    selectAcrossTable(view);
    drop(view, view.state.doc.content.size, true);
    const xml = documentXmlOf(view.state.doc, session);
    expect(xml.indexOf("last")).toBeLessThan(xml.indexOf("<w:tbl>"));
    expect(count(xml, FIRST)).toBe(1);
    expect(count(xml, LAST)).toBe(1);
    view.destroy();
  });

  it("starts the merges over in a table a move cuts into inside a block control", () => {
    const { state } = open(
      `<w:sdt><w:sdtPr><w:id w:val="7"/></w:sdtPr><w:sdtContent>${BODY}</w:sdtContent></w:sdt><w:p/>`
    );
    const from = rangeOfText(state.doc, "merged").from + 2;
    const to = rangeOfText(state.doc, "after").to - 2;
    const cut = state.doc.slice(from, to, true);
    const moved = normalizePasted(
      { slice: cut, newLists: new Map() },
      state,
      true
    ).slice;
    const held: unknown[] = [];
    moved.content.descendants((node) => {
      if (node.type.name === "tableCell") held.push(node.attrs.continuedCells);
    });
    expect(held.length).toBeGreaterThan(0);
    expect(held.every((value) => value === null)).toBe(true);
  });

  it("gives a copied footnote cells of its own", () => {
    const { state } = open();
    const story = copiedNoteStory(state.doc.child(0), null);
    const held: unknown[] = [];
    story.descendants((node) => {
      held.push(node.attrs.continuedCells, node.attrs.key);
    });
    expect(held.every((value) => value === null || value === undefined)).toBe(
      true
    );
  });

  it("writes a kept cell once when two tables claim it", () => {
    const pair =
      '<w:bookmarkStart w:id="3" w:name="held"/><w:bookmarkEnd w:id="3"/>';
    const kept = withInside(FIRST, pair);
    const { state, session } = open(BODY.replace(FIRST, kept));
    const twice = state.tr.insert(
      state.doc.content.size,
      state.doc.child(0).copy(state.doc.child(0).content)
    ).doc;
    const xml = documentXmlOf(twice, session);
    expect(count(xml, "<w:tbl>")).toBe(2);
    expect(count(xml, kept)).toBe(1);
    expect(count(xml, "0A0A0A02")).toBe(1);
  });
});

describe("telling a changed continuing cell apart", () => {
  const original = makeDeclaredDocx(BODY);

  it("still passes a file only commented on", () => {
    const { state, session } = open();
    const submitted = exportDocx(commentOn(state, "c3").doc, session);
    expect(onlyCommentsChangedBy(original, submitted, "me")).toEqual({
      ok: true,
    });
  });

  it.each([
    ["the text", "hidden one", "hidden two"],
    ["the shading", "0000FF", "0000EE"],
    ["a border", 'w:color="FF0000"', 'w:color="EE0000"'],
    ["the paragraph properties", '<w:spacing w:after="0"/>', ""],
  ])("turns down a file that changed %s of one", (_name, from, to) => {
    const { state, session } = open(BODY.replace(from, to));
    const submitted = exportDocx(commentOn(state, "c3").doc, session);
    expect(onlyCommentsChangedBy(original, submitted, "me")).toEqual({
      ok: false,
      reason: "body-changed",
    });
  });

  it("reports the table as changed in its formatting", () => {
    const changed = makeDocx(BODY.replace("hidden one", "hidden two"));
    expect(compareDocx(makeDocx(BODY), changed).blocks).toMatchObject([
      { block: "table", kind: "changed", change: "formatting", rows: [] },
    ]);
  });
});
