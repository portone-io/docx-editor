// @vitest-environment jsdom
import { Mark, type Node as PMNode } from "prosemirror-model";
import {
  AllSelection,
  type Command,
  type EditorState,
  type Transaction,
} from "prosemirror-state";
import { CellSelection } from "prosemirror-tables";
import type { Step } from "prosemirror-transform";
import { describe, expect, it } from "vitest";
import {
  makeDocx,
  makeNotesDocx,
  NOTE_BODY,
  TINY_PNG_DATA_URL,
} from "./__testing__/docx";
import { posOfText, rangeOfText, select } from "./__testing__/editing";
import { importDocx } from "./docx/importDocx";
import { storyFromText, storyOf } from "./docx/story";
import * as commands from "./editor/commands/index";
import { createEditorState, createEditorView } from "./editor/createEditor";
import { documentOf, storyDocument } from "./editor/editorDocument";
import { noteExtensions, noteHost } from "./editor/notes/noteSurface";
import { setProtection } from "./editor/plugins/documentProtection";
import { createStoryView } from "./editor/stories/storyView";
import {
  EDIT_GUARDS,
  type EditGuardName,
  type EditIntent,
} from "./schema/guards";
import type { EditingProtection } from "./schema/protection";
import { type StoryKey, storyKey } from "./schema/stories";
import { DEFAULT_FONT_FALLBACKS } from "./styles/fontStack";
import * as table from "./table";

/**
 * Every command the package exports answers truthfully wherever a guard could refuse it
 * (`schema/guards`): over locked content, over the markers a document is preserved with, and under
 * every protection the editor can run under (`schema/protection`).
 *
 * The invariant: a command reporting false must change nothing when it is dispatched, and one
 * reporting true must change something. A command that reports true and is then refused by a guard
 * draws a live control that swallows the click; one that reports false and dispatches anyway would
 * be worse still. Both are the same fault, and this file is the only thing that checks it, so the
 * list of commands is written out by hand: half of them are factories (`setParagraphAlign(align)`,
 * `insertTable({rows, columns})`) that no reflection would reach.
 *
 * `NOT_A_COMMAND` carries everything else the two entries export, each with the reason it is not
 * a command, and the last test here fails the moment an export appears in neither list. That is
 * what stops a new command from being added without an answer to this question.
 *
 * `PLACES` names the guards each place draws a refusal from, and two tests hold that naming to what
 * happens. One runs every command at the place with each guard listening in on itself and compares
 * the guards that answered no against the names, so a place cannot name a guard that refuses
 * nothing there and a guard cannot stop refusing without a word. The other fails the moment a
 * registered guard has nowhere here to be put to the test, which is what stops a guard from being
 * added and never exercised.
 */

const runXml = (text: string) =>
  `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;

const lockPr = (val: string) =>
  `<w:sdtPr><w:id w:val="7"/><w:lock w:val="${val}"/></w:sdtPr>`;

/** The value that shuts both clauses of the lock, which is the one this editor writes */
const lockedPr = lockPr("sdtContentLocked");

const control = (inner: string, pr = lockedPr) =>
  `<w:sdt>${pr}<w:sdtContent>${inner}</w:sdtContent></w:sdt>`;

const cellXml = (inner: string) => `<w:tc><w:p>${inner}</w:p></w:tc>`;

const blockXml = (text: string) => `<w:p>${runXml(text)}</w:p>`;

/** A control that names `w:group`, whose contents are shut whatever its lock says (§17.5.2.17) */
const groupPr = '<w:sdtPr><w:id w:val="7"/><w:group/></w:sdtPr>';

/** A control stating no lock at all, which is what supersedes the group it stands in */
const openPr = '<w:sdtPr><w:id w:val="8"/></w:sdtPr>';

/** A second such control, so that a block-level one standing open has a number of its own */
const openBlockPr = '<w:sdtPr><w:id w:val="10"/></w:sdtPr>';

/** A run with formatting and no characters */
const BLANK_RUN =
  '<w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t xml:space="preserve"></w:t></w:r>';

/**
 * The shapes a lock comes in, in both the places it can stand and over each of the values whose
 * two clauses differ.
 *
 * A body paragraph holding a control that shuts both clauses over "bc", then one holding the two
 * controls with a single clause each: `contentLocked` over "ef", whose contents are shut and which
 * may still be taken away whole, and `sdtLocked` over "gh", whose contents stand open and which may
 * not. Then a two by two table whose top left cell stands inside a control that shuts both
 * clauses, and a three column table carrying the same two single-clause values on its cells.
 */
const BODY =
  `<w:p>${runXml("a")}${control(runXml("bc"))}${runXml("d")}</w:p>` +
  "<w:p>" +
  control(runXml("ef"), lockPr("contentLocked")) +
  control(runXml("gh"), lockPr("sdtLocked")) +
  "</w:p>" +
  "<w:tbl>" +
  '<w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid>' +
  `<w:tr>${control(cellXml(runXml("TopLeft")))}${cellXml(runXml("TopRight"))}</w:tr>` +
  `<w:tr>${cellXml(runXml("BottomLeft"))}${cellXml(runXml("BottomRight"))}</w:tr>` +
  "</w:tbl>" +
  "<w:tbl>" +
  '<w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/>' +
  '<w:gridCol w:w="1000"/></w:tblGrid>' +
  "<w:tr>" +
  control(cellXml(runXml("ShutCell")), lockPr("contentLocked")) +
  control(cellXml(runXml("KeptCell")), lockPr("sdtLocked")) +
  cellXml(runXml("PlainCell")) +
  "</w:tr>" +
  `<w:tr>${cellXml(runXml("Under1"))}${cellXml(runXml("Under2"))}${cellXml(runXml("Under3"))}</w:tr>` +
  "</w:tbl>" +
  // A third table whose first row stands inside a control that shuts both clauses, so that the
  // carrier put to the test is the row rather than a cell of it
  "<w:tbl>" +
  '<w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid>' +
  control(
    `<w:tr>${cellXml(runXml("ShutRow"))}${cellXml(runXml("ShutRowRight"))}</w:tr>`
  ) +
  `<w:tr>${cellXml(runXml("BesideRow"))}${cellXml(runXml("BesideRowRight"))}</w:tr>` +
  "</w:tbl>" +
  // The same values again where the control is a block of the body rather than a mark or a cell,
  // and a group holding a control of its own, which supersedes what the group shuts
  control(blockXml("BlockShut")) +
  control(blockXml("BlockKept"), lockPr("sdtLocked")) +
  control(blockXml("BlockGroup"), groupPr) +
  control(control(blockXml("InGroup"), openPr), groupPr) +
  // A block control nothing shuts, with a paragraph ahead of it for a selection to run in from:
  // what stands in the way there is the control's edge alone
  blockXml("before the open control") +
  control(blockXml("BlockOpen"), openBlockPr) +
  // The same lock on a control the file wrote with nothing inside it, at both the levels such a
  // control stands at: between the words of a paragraph, and between paragraphs of its own
  `<w:p>${runXml("EmptyBefore")}${control("")}${runXml("EmptyAfter")}</w:p>` +
  // A control holding nothing but a highlighted run with no text, the blank a form leaves to fill
  `<w:p>${runXml("BlankBefore")}${control(BLANK_RUN)}</w:p>` +
  blockXml("EmptyAbove") +
  control("") +
  blockXml("EmptyBelow") +
  // Plain on both sides, so a selection over the boundary between them meets no lock
  blockXml("BoundaryAbove") +
  blockXml("BoundaryBelow");

/**
 * A paragraph a bookmark range is anchored inside, which the editor preserves and never edits.
 * Text stands on either side of both markers, so a selection can run across one of them without
 * leaving the paragraph, and these two are the only raw inlines the document holds.
 */
const BOOKMARK_P =
  "<w:p>" +
  runXml("m") +
  '<w:bookmarkStart w:id="9" w:name="b"/>' +
  runXml("k") +
  '<w:bookmarkEnd w:id="9"/>' +
  runXml("n") +
  "</w:p>";

/**
 * A paragraph that ends a section, and a plain one ahead of it for a selection to run in from.
 *
 * The break lives in the paragraph mark, so joining that paragraph into the one above would take
 * the whole section with it. The pair stands at the very end, where no other place reaches it.
 */
const SECTION_BODY =
  `<w:p>${runXml("ahead")}</w:p>` +
  '<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr>' +
  `${runXml("ends")}</w:p>`;

const FIELD_P =
  `<w:p>${runXml("field before")}<w:r>` +
  '<w:fldChar w:fldCharType="begin"/>' +
  "<w:instrText> PAGE </w:instrText>" +
  '<w:fldChar w:fldCharType="end"/></w:r>' +
  `${runXml("field after")}</w:p>`;

function opened(protection: EditingProtection): EditorState {
  return createEditorState(
    importDocx(
      makeNotesDocx(BODY + NOTE_BODY + BOOKMARK_P + FIELD_P + SECTION_BODY)
    ).doc,
    {
      protection,
      author: { id: "me", name: "Me" },
    }
  );
}

/** The three standings a state can be built with, each of which every command is put to */
const PROTECTIONS: readonly EditingProtection[] = [
  "none",
  "comments",
  "readOnly",
];

const COMMENTED_RUN =
  '<w:commentRangeStart w:id="0"/>' +
  runXml("Commented") +
  '<w:commentRangeEnd w:id="0"/>' +
  '<w:r><w:commentReference w:id="0"/></w:r>';

function commentState(
  locked: boolean,
  protection: EditingProtection = "none"
): EditorState {
  const content = locked ? control(COMMENTED_RUN) : COMMENTED_RUN;
  return createEditorState(importDocx(makeDocx(`<w:p>${content}</w:p>`)).doc, {
    protection,
    author: { id: "me", name: "Me" },
  });
}

/** The position of the cell holding this text */
function cellPos(doc: PMNode, needle: string): number {
  let found = -1;
  doc.descendants((node, pos) => {
    if (
      found < 0 &&
      node.type.spec.tableRole === "cell" &&
      node.textContent === needle
    ) {
      found = pos;
    }
    return true;
  });
  if (found < 0) throw new Error(`no cell holding: ${needle}`);
  return found;
}

function caretIn(needle: string, protection: EditingProtection): EditorState {
  const state = opened(protection);
  return select(state, posOfText(state.doc, needle));
}

/** The selection covering exactly this text, which is the whole of the control wrapping it */
function overText(needle: string, protection: EditingProtection): EditorState {
  const state = opened(protection);
  const inside = posOfText(state.doc, needle);
  return select(state, inside - 1, inside - 1 + needle.length);
}

/** Where the first node of this type stands, and how much room it takes */
function nodeSpan(
  doc: PMNode,
  typeName: string
): { pos: number; size: number } {
  const spans: { pos: number; size: number }[] = [];
  doc.descendants((node, pos) => {
    if (spans.length === 0 && node.type.name === typeName) {
      spans.push({ pos, size: node.nodeSize });
    }
    return spans.length === 0;
  });
  const first = spans[0];
  if (first === undefined) throw new Error(`no ${typeName} in the document`);
  return first;
}

/** A selection running from the character before that node to the character after it */
function acrossNode(
  typeName: string,
  protection: EditingProtection
): EditorState {
  const state = opened(protection);
  const { pos, size } = nodeSpan(state.doc, typeName);
  return select(state, pos - 1, pos + size + 1);
}

/**
 * A selection running from the character before the endnote reference to the end of the paragraph
 * it closes, which is where the document puts it
 */
function acrossEndnoteReference(protection: EditingProtection): EditorState {
  const state = opened(protection);
  const spans: { pos: number; size: number }[] = [];
  state.doc.descendants((node, pos) => {
    if (node.type.name === "noteReference" && node.attrs.kind === "endnote") {
      spans.push({ pos, size: node.nodeSize });
    }
    return spans.length === 0;
  });
  const reference = spans[0];
  if (reference === undefined) throw new Error("no endnote reference");
  return select(state, reference.pos - 1, reference.pos + reference.size);
}

/** A caret standing right after that node */
function afterNode(
  typeName: string,
  protection: EditingProtection
): EditorState {
  const state = opened(protection);
  const { pos, size } = nodeSpan(state.doc, typeName);
  return select(state, pos + size);
}

function cellsSelected(
  anchor: string,
  head: string,
  protection: EditingProtection
): EditorState {
  const state = opened(protection);
  return state.apply(
    state.tr.setSelection(
      CellSelection.create(
        state.doc,
        cellPos(state.doc, anchor),
        cellPos(state.doc, head)
      )
    )
  );
}

/** Where the selection stands, which is what decides whether a guard is in the way */
interface Place {
  name: string;
  state: (protection: EditingProtection) => EditorState;
  /**
   * The guards (`schema/guards`) a command is refused by here, over the three protections.
   *
   * This is not a note: "the guards each place names" runs every command at the place with each
   * guard listening in on itself, and holds the guards that answered no against exactly this list.
   * A guard no place names is a guard nothing in this file ever puts to the test, so the test after
   * it refuses one, and the answer to that is a place rather than a name.
   */
  guards: readonly EditGuardName[];
}

const PLACES: readonly Place[] = [
  {
    name: "a caret in body text no control covers",
    guards: ["protection"],
    state: (protection) => caretIn("a", protection),
  },
  {
    name: "a caret inside a locked control",
    guards: ["protection", "lock"],
    state: (protection) => caretIn("bc", protection),
  },
  {
    name: "a selection running across a locked control",
    guards: ["protection", "lock"],
    state: (protection) => {
      const state = opened(protection);
      return select(state, 1, state.doc.child(0).content.size + 1);
    },
  },
  {
    name: "a caret inside a locked cell",
    guards: ["protection", "lock"],
    state: (protection) => caretIn("TopLeft", protection),
  },
  {
    name: "a caret in a cell no lock stands in",
    guards: ["protection", "lock"],
    state: (protection) => caretIn("BottomRight", protection),
  },
  {
    name: "a block of cells one of which is locked",
    guards: ["protection", "lock"],
    state: (protection) => cellsSelected("TopLeft", "TopRight", protection),
  },
  {
    name: "a block of cells no lock stands in",
    guards: ["protection", "lock"],
    state: (protection) =>
      cellsSelected("BottomLeft", "BottomRight", protection),
  },
  {
    name: "a caret inside a control whose contents alone are locked",
    guards: ["protection", "lock"],
    state: (protection) => caretIn("ef", protection),
  },
  {
    name: "a selection covering such a control whole, which may still be deleted",
    guards: ["protection", "lock"],
    state: (protection) => overText("ef", protection),
  },
  {
    // The clause shuts deletion alone, so the contents stand open and the lock refuses nothing
    // here. The place is what proves it: every command works inside such a control
    name: "a caret inside a control locked against deletion alone",
    guards: ["protection"],
    state: (protection) => caretIn("gh", protection),
  },
  {
    // Everything such a control holds is its contents, which stand open: replacing them keeps it
    name: "a selection of everything a control locked against deletion alone holds",
    guards: ["protection"],
    state: (protection) => overText("gh", protection),
  },
  {
    // Reaching past it, the selection holds the control itself, which may not be taken away
    name: "a selection taking a control locked against deletion alone away with the text before it",
    guards: ["protection", "lock"],
    state: (protection) => {
      const state = opened(protection);
      const from = posOfText(state.doc, "ef") - 1;
      return select(state, from, posOfText(state.doc, "gh") + 1);
    },
  },
  {
    name: "a caret inside a cell whose contents alone are locked",
    guards: ["protection", "lock"],
    state: (protection) => caretIn("ShutCell", protection),
  },
  {
    name: "a caret inside a cell locked against deletion alone",
    guards: ["protection", "lock"],
    state: (protection) => caretIn("KeptCell", protection),
  },
  {
    name: "a block of cells one of which is locked against deletion alone",
    guards: ["protection", "lock"],
    state: (protection) => cellsSelected("KeptCell", "PlainCell", protection),
  },
  {
    name: "a caret inside a locked row",
    guards: ["protection", "lock"],
    state: (protection) => caretIn("ShutRow", protection),
  },
  {
    name: "a block of cells in a locked row",
    guards: ["protection", "lock"],
    state: (protection) => cellsSelected("ShutRow", "ShutRowRight", protection),
  },
  {
    name: "a caret in a row standing beside a locked one",
    guards: ["protection", "lock"],
    state: (protection) => caretIn("BesideRow", protection),
  },
  {
    name: "a caret inside a locked block control",
    guards: ["protection", "lock"],
    state: (protection) => caretIn("BlockShut", protection),
  },
  {
    // The clause shuts deletion alone, so the contents stand open and nothing here is refused
    name: "a caret inside a block control locked against deletion alone",
    guards: ["protection"],
    state: (protection) => caretIn("BlockKept", protection),
  },
  {
    name: "a caret inside a block control a w:group shuts",
    guards: ["protection", "lock"],
    state: (protection) => caretIn("BlockGroup", protection),
  },
  {
    // A control inside a group supersedes what the group shuts, so its text is ordinary text
    name: "a caret inside a control a w:group holds",
    guards: ["protection"],
    state: (protection) => caretIn("InGroup", protection),
  },
  {
    // A replacement closing itself here would have to carry what survives inside the control out
    // of it, or what survives outside into it, so every command that replaces the selection is
    // refused whole (`schema/controlEdges`)
    name: "a selection running from body text into a block control",
    guards: ["protection", "controlEdge"],
    state: (protection) => {
      const state = opened(protection);
      return select(
        state,
        posOfText(state.doc, "before the open control"),
        posOfText(state.doc, "BlockOpen") + 2
      );
    },
  },
  {
    name: "a caret against a control a paragraph holds with nothing inside it",
    guards: ["protection"],
    state: (protection) => afterNode("sdtEmptyInline", protection),
  },
  {
    // What is typed there stands beside the control, whose lock keeps its blank
    name: "a caret after the blank a locked control holds",
    guards: ["protection", "lock"],
    state: (protection) => afterNode("emptyRun", protection),
  },
  {
    // The lock refuses the whole replacement, the control being covered and taken away with it
    name: "a selection covering a control a paragraph holds with nothing inside it",
    guards: ["protection", "lock"],
    state: (protection) => acrossNode("sdtEmptyInline", protection),
  },
  {
    // A character either side of it, so the stretch is one the user can see as well as one that
    // covers the control whole
    name: "a selection covering a control that stands between paragraphs with nothing inside it",
    guards: ["protection", "lock"],
    state: (protection) => {
      const state = opened(protection);
      return select(
        state,
        posOfText(state.doc, "EmptyAbove") + "EmptyAbove".length - 1,
        posOfText(state.doc, "EmptyBelow") + 1
      );
    },
  },
  {
    // Protection alone: nothing here is refused, there is simply nothing for a command to reach
    name: "a selection covering the boundary between two paragraphs and no character of either",
    guards: ["protection"],
    state: (protection) => {
      const state = opened(protection);
      return select(
        state,
        rangeOfText(state.doc, "BoundaryAbove").to,
        rangeOfText(state.doc, "BoundaryBelow").from
      );
    },
  },
  {
    // A bookmark's end goes with its text or back in beside it, so nothing is refused for its sake
    name: "a selection running across a bookmark marker",
    guards: ["protection"],
    state: (protection) => acrossNode("rawInline", protection),
  },
  {
    // With the marker back in, a deletion here would leave the document as it was
    name: "a selection holding a bookmark marker and nothing else",
    guards: ["protection", "preserved"],
    state: (protection) => {
      const state = opened(protection);
      const { pos, size } = nodeSpan(state.doc, "rawInline");
      return select(state, pos, pos + size);
    },
  },
  {
    // A marker is lost by being replaced, and a caret replaces nothing, so the guard stands aside
    // and everything typed beside a marker goes in
    name: "a caret against a bookmark marker",
    guards: ["protection"],
    state: (protection) => afterNode("rawInline", protection),
  },
  {
    name: "a selection running across a field piece",
    guards: ["protection", "preserved"],
    state: (protection) => acrossNode("rawRunContent", protection),
  },
  {
    // A note reference may be deleted, and the note it calls goes with it
    name: "a selection running across a footnote reference",
    guards: ["protection"],
    state: (protection) => acrossNode("noteReference", protection),
  },
  {
    name: "a selection running across an endnote reference",
    guards: ["protection"],
    state: acrossEndnoteReference,
  },
  {
    // The selection crosses the boundary the break sits on, so anything that replaces it joins
    // the section paragraph away. Every command is refused here, legitimate deletions included:
    // the guard cannot yet tell one from the other, which
    // `features/pages-and-sections.mdx` writes down as a limit
    name: "a selection running across a section paragraph",
    guards: ["protection", "section"],
    state: (protection) => {
      const state = opened(protection);
      return select(
        state,
        posOfText(state.doc, "ahead"),
        posOfText(state.doc, "ends")
      );
    },
  },
  {
    // The history is empty in a freshly opened document, so undo and redo have nothing to take
    // back anywhere else, and this is where their answering true is put to the test
    name: "a caret after an edit, so the history holds something",
    guards: ["protection"],
    state: (protection) => {
      // The edit is made with nothing shut and the protection put on after, the way a mode is
      // switched on a document already worked on, so the history holds something under each
      const edited = caretIn("a", "none");
      const state = edited.apply(
        edited.tr.insertText("x", edited.selection.from)
      );
      return state.apply(
        setProtection(state.tr, {
          protection,
          author: { id: "me", name: "Me" },
          editableComments: "own",
        })
      );
    },
  },
];

const A_PICTURE = {
  src: TINY_PNG_DATA_URL,
  extent: { cx: 952500, cy: 952500 },
};

/** One exported command, under the name it is exported as */
interface CommandCase {
  /** The exported name, which is what the completeness test counts */
  name: string;
  command: Command;
}

const CASES: readonly CommandCase[] = [
  {
    name: "addComment",
    command: commands.addComment({ text: "note", author: "Author" }),
  },
  {
    name: "addCommentReply",
    command: commands.addCommentReply("0", {
      text: "reply",
      author: "Author",
    }),
  },
  { name: "updateComment", command: commands.updateComment("0", "note") },
  {
    name: "setCommentBody",
    command: commands.setCommentBody("0", storyFromText("note")),
  },
  {
    name: "updateCommentReply",
    command: commands.updateCommentReply("0", "1", "reply"),
  },
  { name: "removeComment", command: commands.removeComment("0") },
  {
    name: "removeCommentReply",
    command: commands.removeCommentReply("0", "1"),
  },
  {
    name: "setCommentResolved",
    command: commands.setCommentResolved("0", true),
  },
  { name: "selectComment", command: commands.selectComment("0") },
  { name: "insertFootnote", command: commands.insertFootnote },
  { name: "openFootnote", command: commands.openFootnote("2") },
  {
    name: "setFootnoteBody",
    command: commands.setFootnoteBody("2", storyFromText("note")),
  },
  { name: "insertEndnote", command: commands.insertEndnote },
  { name: "openEndnote", command: commands.openEndnote("3") },
  {
    name: "setEndnoteBody",
    command: commands.setEndnoteBody("3", storyFromText("note")),
  },
  { name: "decreaseIndent", command: commands.decreaseIndent },
  { name: "increaseIndent", command: commands.increaseIndent },
  { name: "decreaseListLevel", command: commands.decreaseListLevel },
  { name: "increaseListLevel", command: commands.increaseListLevel },
  { name: "toggleBulletList", command: commands.toggleBulletList },
  { name: "toggleNumberedList", command: commands.toggleNumberedList },
  { name: "toggleBold", command: commands.toggleBold },
  { name: "toggleItalic", command: commands.toggleItalic },
  { name: "toggleStrike", command: commands.toggleStrike },
  { name: "toggleUnderline", command: commands.toggleUnderline },
  { name: "setFontFamily", command: commands.setFontFamily("Arial") },
  { name: "setFontSize", command: commands.setFontSize(18) },
  { name: "setTextColor", command: commands.setTextColor("#ff0000") },
  {
    name: "setTextBackground",
    command: commands.setTextBackground("#ffff00"),
  },
  {
    name: "setParagraphAlign",
    command: commands.setParagraphAlign("center"),
  },
  {
    name: "setParagraphStyle",
    command: commands.setParagraphStyle("Heading1"),
  },
  {
    name: "setLineSpacing",
    command: commands.setLineSpacing({ rule: "auto", lines: 2 }),
  },
  { name: "setLink", command: commands.setLink("https://example.com") },
  { name: "removeLink", command: commands.removeLink },
  { name: "insertImage", command: commands.insertImage(A_PICTURE) },
  { name: "insertLineBreak", command: commands.insertLineBreak },
  { name: "insertPageBreak", command: commands.insertPageBreak },
  { name: "insertTab", command: commands.insertTab },
  {
    name: "insertTable",
    command: commands.insertTable({ rows: 2, columns: 2 }),
  },
  { name: "lockSelection", command: commands.lockSelection },
  { name: "unlockSelection", command: commands.unlockSelection },
  { name: "undo", command: commands.undo },
  { name: "redo", command: commands.redo },
  { name: "addRowBefore", command: table.addRowBefore },
  { name: "addRowAfter", command: table.addRowAfter },
  { name: "deleteRow", command: table.deleteRow },
  { name: "addColumnBefore", command: table.addColumnBefore },
  { name: "addColumnAfter", command: table.addColumnAfter },
  { name: "deleteColumn", command: table.deleteColumn },
  { name: "deleteTable", command: table.deleteTable },
  { name: "mergeCells", command: table.mergeCells },
  { name: "splitCell", command: table.splitCell },
  { name: "setCellBorders", command: table.setCellBorders("all") },
  {
    name: "setCellBorderColor",
    command: table.setCellBorderColor("#333333"),
  },
  {
    name: "setCellBackground",
    command: table.setCellBackground("#eeeeee"),
  },
  {
    name: "setCellVerticalAlign",
    command: table.setCellVerticalAlign("bottom"),
  },
  {
    name: "setCellPadding",
    command: table.setCellPadding({ left: 6 }),
  },
];

/**
 * Everything else the two entries export, with the reason it answers no such question.
 *
 * `canFormatText`, `canSetLineSpacing`, `canSetParagraphAlign`, `canDecreaseIndent`,
 * `canIncreaseIndent`, `canInsertImage`, `canInsertTable`, `canMergeCells`, `canSplitCell` and
 * `canSetCellBorderColor` are the queries the controls are drawn from; each is checked beside the
 * command it gates in that command's own test file. `canRunCommand` is the question asked of a
 * command the package does not own, so there is no command here for it to disagree with.
 */
const NOT_A_COMMAND: Readonly<Record<string, string>> = {
  IMAGE_FILE_ACCEPT: "the accept string a file picker is given",
  SINGLE_LINE_SPACING: "a line spacing value",
  activeCellBackground: "a query about the selected cells",
  activeCellBorderColor: "a query about the selected cells",
  activeCellPadding: "a query about the selected cells",
  activeCellVerticalAlign: "a query about the selected cells",
  activeFontFamily: "a query about the selection",
  activeFontSize: "a query about the selection",
  activeLineSpacing: "a query about the selection",
  activeLink: "a query about the selection",
  activeLinkSpan: "a query about the selection, the locks left to the commands",
  activeListKind: "a query about the selection",
  activeParagraphAlign: "a query about the selection",
  activeParagraphStyle: "a query about the selection",
  activeTextBackground: "a query about the selection",
  activeTextColor: "a query about the selection",
  canDecreaseIndent: "the query the decrease-indent button is drawn from",
  canAddComment: "the query the add-comment button is drawn from",
  canEditComment:
    "the query the edit and delete buttons of a comment are drawn from",
  canExport: "the query an export control is drawn from",
  canFormatText: "the query the character formatting controls are drawn from",
  canIncreaseIndent: "the query the increase-indent button is drawn from",
  canInsertEndnote: "the query an insert-endnote control is drawn from",
  canInsertFootnote: "the query an insert-footnote control is drawn from",
  canInsertImage: "the query the image button is drawn from",
  canInsertTable: "the query the insert-table button is drawn from",
  canMergeCells: "the query the merge row is drawn from",
  canRunCommand: "the question asked of a command the package does not own",
  canSetCellBorderColor: "the query the border colour picker is drawn from",
  canSetCellFormatting: "the query the cell layout controls are drawn from",
  canSetLineSpacing: "the query the spacing menu is drawn from",
  canSetLink: "the query the link button is drawn from",
  canSetParagraphAlign: "the query the alignment menu is drawn from",
  canSplitCell: "the query the split row is drawn from",
  documentBodyWidthPx: "a measurement read off the open document",
  documentComments: "the comments displayed alongside the document",
  documentDefaults: "the formatting the document declares",
  documentExportProblems:
    "what would stop the document from being written back",
  documentFidelity: "what the document holds that the editor cannot model",
  documentFontNames: "the fonts the document names",
  documentHasLocked: "a query about the document",
  documentNotes:
    "the notes drawn at the foot of their pages and after the last page",
  documentParagraphStyles: "the styles the document defines",
  editingProtection: "a query about what the editor as a whole may receive",
  fittedExtent: "the rule an oversized image is shrunk by",
  imageFilesIn: "picks the image files out of a picker, clipboard or drag",
  insertImageFiles: "reads the files first, then runs `insertImage`",
  isBoldActive: "a query about the selection",
  isInList: "a query about the selection, answered whatever the lock says",
  isInTable: "the query the table buttons are drawn from",
  isItalicActive: "a query about the selection",
  isStrikeActive: "a query about the selection",
  isUnderlineActive: "a query about the selection",
  readImageFile: "reads one file and gives the size it comes in at",
  selectionLock: "a query about the selection",
  selectionTouchesLocked: "a query about the selection",
};

function sameMarks(
  a: readonly Mark[] | null,
  b: readonly Mark[] | null
): boolean {
  return Mark.sameSet(a ?? [], b ?? []);
}

/** Whether running the command left the state exactly as it stood */
function unchanged(before: EditorState, after: EditorState): boolean {
  return (
    before.doc.eq(after.doc) &&
    before.selection.eq(after.selection) &&
    sameMarks(before.storedMarks, after.storedMarks)
  );
}

/**
 * Runs the command for real and reports both its answer and whether anything moved.
 *
 * Every transaction goes through `apply`, which is where the lock guard stands, so a refused edit
 * shows up here as nothing having changed. Each transaction is applied to the state the one before
 * it produced, so a command that dispatches twice is followed properly.
 */
function attempt(
  state: EditorState,
  command: Command
): { answered: boolean; changed: boolean } {
  let after = state;
  const answered = command(state, (tr) => {
    after = after.apply(tr);
  });
  return { answered, changed: !unchanged(state, after) };
}

describe.each(PROTECTIONS)(
  "every exported command over guarded content under %s",
  (protection) => {
    describe.each(PLACES)("with $name", ({ state }) => {
      it.each(CASES)("$name says what dispatching it does", ({ command }) => {
        const before = state(protection);
        const { answered, changed } = attempt(before, command);
        expect(
          changed,
          answered
            ? "the command reported that it applies, and dispatching it changed nothing"
            : "the command reported that it does not apply, and dispatching it changed something"
        ).toBe(answered);
      });
    });
  }
);

describe("comment commands over a real comment anchor", () => {
  it.each([
    [
      "add reply",
      commands.addCommentReply("0", { text: "reply", author: "A" }),
    ],
    ["update", commands.updateComment("0", "updated")],
    ["resolve", commands.setCommentResolved("0", true)],
    ["remove", commands.removeComment("0")],
  ] as const)("refuses to %s inside locked content", (_name, command) => {
    expect(attempt(commentState(true), command)).toEqual({
      answered: false,
      changed: false,
    });
  });

  it.each([
    [
      "add reply",
      commands.addCommentReply("0", { text: "reply", author: "A" }),
    ],
    ["update", commands.updateComment("0", "updated")],
    ["resolve", commands.setCommentResolved("0", true)],
    ["remove", commands.removeComment("0")],
  ] as const)("can %s outside locked content", (_name, command) => {
    expect(attempt(commentState(false), command)).toEqual({
      answered: true,
      changed: true,
    });
  });

  it("selects a locked comment without treating selection as an edit", () => {
    expect(attempt(commentState(true), commands.selectComment("0"))).toEqual({
      answered: true,
      changed: true,
    });
  });

  it.each([
    [
      "add reply",
      commands.addCommentReply("0", { text: "reply", author: "A" }),
    ],
    ["update", commands.updateComment("0", "updated")],
    ["resolve", commands.setCommentResolved("0", true)],
    ["remove", commands.removeComment("0")],
  ] as const)("can %s under the comments protection", (_name, command) => {
    expect(attempt(commentState(false, "comments"), command)).toEqual({
      answered: true,
      changed: true,
    });
  });

  it.each([
    [
      "add reply",
      commands.addCommentReply("0", { text: "reply", author: "A" }),
    ],
    ["update", commands.updateComment("0", "updated")],
    ["resolve", commands.setCommentResolved("0", true)],
    ["remove", commands.removeComment("0")],
  ] as const)("refuses to %s under readOnly", (_name, command) => {
    expect(attempt(commentState(false, "readOnly"), command)).toEqual({
      answered: false,
      changed: false,
    });
  });
});

/**
 * A toggle decides from a query and edits through a filter, and the two have to agree about which
 * pieces are in play. Where they disagreed, the query counted a locked stretch the edit skipped, so
 * the first press turned bold on over the rest and every press after it asked for on again and
 * changed nothing, leaving no way to take it off.
 */
const TOGGLES: readonly CommandCase[] = [
  { name: "toggleBold", command: commands.toggleBold },
  { name: "toggleItalic", command: commands.toggleItalic },
  { name: "toggleStrike", command: commands.toggleStrike },
  { name: "toggleUnderline", command: commands.toggleUnderline },
  { name: "toggleBulletList", command: commands.toggleBulletList },
  { name: "toggleNumberedList", command: commands.toggleNumberedList },
];

/** The state a command leaves behind, every transaction applied through the guard */
function afterRunning(state: EditorState, command: Command): EditorState {
  let after = state;
  command(state, (tr) => {
    after = after.apply(tr);
  });
  return after;
}

describe("every toggle over guarded content", () => {
  describe.each(PLACES)("with $name", ({ state }) => {
    it.each(TOGGLES)("$name takes back what it put on", ({ command }) => {
      const before = state("none");
      const once = afterRunning(before, command);
      // A toggle with nothing to reach here says so by changing nothing, which is its own business
      if (before.doc.eq(once.doc)) return;

      const twice = afterRunning(once, command);
      expect(
        twice.doc.eq(before.doc),
        "pressing it twice left the document somewhere else, so what the first press did cannot be undone by the second"
      ).toBe(true);
    });
  });
});

/**
 * What a guard answers with, which is the shape the three judgements have in common.
 *
 * A guard is written as one of the two judgements and never both (`schema/editGuard`), so this is
 * wider than any single guard; it exists because assigning a guard to it is how the answers it
 * gives can be written down without the registry having to be built a second way.
 */
interface GuardMethods {
  shuts(intent: EditIntent, state: EditorState): boolean;
  step?(step: Step, before: PMNode, after: PMNode, state: EditorState): boolean;
  change?(tr: Transaction, state: EditorState): boolean;
}

/**
 * Runs the work with every registered guard listening in on itself, and answers the guards that
 * refused something while it ran.
 *
 * A refusal is a `shuts` answering true or a `step` or a `change` answering false, which are the
 * three ways a guard turns an edit down (`schema/guards`). Both entry points stop at the first
 * refusal, so a guard standing behind one that has already refused goes unasked; running the same
 * place under each protection is what brings the ones behind `protection` out.
 */
function guardsRefusing(work: () => void): Set<EditGuardName> {
  const refused = new Set<EditGuardName>();
  const restore = EDIT_GUARDS.map((guard) => {
    const methods: GuardMethods = guard;
    const { shuts, step, change } = methods;
    methods.shuts = (intent, state) => {
      const open = shuts.call(guard, intent, state);
      if (open) refused.add(guard.name);
      return open;
    };
    if (step) {
      methods.step = (one, before, after, state) => {
        const allowed = step.call(guard, one, before, after, state);
        if (!allowed) refused.add(guard.name);
        return allowed;
      };
    }
    if (change) {
      methods.change = (tr, state) => {
        const allowed = change.call(guard, tr, state);
        if (!allowed) refused.add(guard.name);
        return allowed;
      };
    }
    return () => {
      methods.shuts = shuts;
      if (step) methods.step = step;
      if (change) methods.change = change;
    };
  });

  try {
    work();
  } finally {
    for (const undo of restore) undo();
  }
  return refused;
}

/**
 * The `guards` each place names is checked against the guards that answer, rather than read as a
 * note beside it.
 *
 * Without this, a place could name a guard that refuses nothing there, and a guard could be taken
 * out of `EDIT_GUARDS` without a word from this file: the predicate a command reports from and the
 * dispatch it is refused at ask the same list, so the two go on agreeing with each other while both
 * stop refusing.
 */
describe("the guards each place names", () => {
  it.each(PLACES)(
    "$name is where exactly those refuse",
    ({ state, guards }) => {
      const states = PROTECTIONS.map((protection) => state(protection));
      const refused = guardsRefusing(() => {
        for (const opened of states) {
          for (const { command } of CASES) attempt(opened, command);
        }
      });

      expect(
        [...refused].sort(),
        "the guards that refused a command here are not the ones this place names"
      ).toEqual([...guards].sort());
    }
  );
});

describe("the list of places above", () => {
  it("holds a place every registered guard can refuse at", () => {
    const named = new Set(PLACES.flatMap((place) => place.guards));
    const unexercised = EDIT_GUARDS.map((guard) => guard.name).filter(
      (name) => !named.has(name)
    );

    expect(
      unexercised,
      `registered in EDIT_GUARDS but no place puts it to the test: ${unexercised.join(", ")}\nAdd a place this guard refuses at, and name the guard in that place's \`guards\`.`
    ).toEqual([]);
  });
});

/**
 * The same question asked of a note being edited.
 *
 * A note is edited in a view of its own, whose edits reach the document as `setFootnoteBody`
 * (`editor/stories`), so the controls above are drawn from a state no guard of the document is
 * asked about directly. Without this table there would be nothing to catch a live button whose
 * click the document then swallows.
 */
const STORY_FORMATTING: ReadonlySet<string> = new Set([
  "toggleBold",
  "toggleItalic",
  "toggleStrike",
  "toggleUnderline",
  "setFontFamily",
  "setFontSize",
  "setTextColor",
  "setTextBackground",
  "setParagraphAlign",
  "setParagraphStyle",
  "setLineSpacing",
  "decreaseIndent",
  "increaseIndent",
  "insertTab",
  "insertLineBreak",
]);

/** The footnote reference of `NOTE_BODY`, standing inside a control that takes no edit */
const LOCKED_REFERENCE_BODY =
  "<w:p>" +
  control(`${runXml("Text")}<w:r><w:footnoteReference w:id="2"/></w:r>`) +
  "</w:p>";

interface StoryPlace {
  name: string;
  body: string;
  /** The note the caret stands in, which the notes fixture holds under this key */
  key: StoryKey;
}

const STORY_PLACES: readonly StoryPlace[] = [
  {
    name: "a caret in a footnote",
    body: NOTE_BODY,
    key: storyKey("footnote", "2"),
  },
  {
    name: "a caret in a footnote whose reference stands in locked content",
    body: LOCKED_REFERENCE_BODY,
    key: storyKey("footnote", "2"),
  },
  {
    name: "a caret in an endnote",
    body: NOTE_BODY,
    key: storyKey("endnote", "3"),
  },
];

describe.each(PROTECTIONS)(
  "every formatting command in a note under %s",
  (protection) => {
    describe.each(STORY_PLACES)("with $name", ({ body, key }) => {
      it.each(CASES.filter((entry) => STORY_FORMATTING.has(entry.name)))(
        "$name says what dispatching it does",
        ({ command }) => {
          const main = createEditorView({
            mount: document.createElement("div"),
            state: createEditorState(importDocx(makeNotesDocx(body)).doc, {
              protection,
              author: { id: "me", name: "Me" },
            }),
            onStateChange: () => {},
          });
          const story = createStoryView({
            mount: document.createElement("div"),
            host: noteHost(main, () => {}),
            key,
            document: storyDocument(
              documentOf(main.state),
              documentOf(main.state).geometry
            ),
            fontFallbacks: DEFAULT_FONT_FALLBACKS,
            extensions: noteExtensions(main, key, () => "1"),
          });
          // Over the note's text rather than at a caret, so a formatting command has something to
          // put on and its answer is about the document rather than about stored marks
          story.view.dispatch(
            story.view.state.tr.setSelection(
              new AllSelection(story.view.state.doc)
            )
          );
          const before = storyOf(main.state.doc, key);
          const said = story.view.state.doc;

          const answered = command(story.view.state, (tr) =>
            story.view.dispatch(tr)
          );
          const reached = storyOf(main.state.doc, key) !== before;
          const moved = story.view.state.doc !== said;
          story.destroy();
          main.destroy();

          if (!answered) {
            expect(
              reached,
              "the command reported that it does not apply, and dispatching it changed the note"
            ).toBe(false);
            return;
          }
          expect(
            reached,
            "the command reported that it applies and moved the note, and the document took none of it"
          ).toBe(moved);
        }
      );
    });
  }
);

describe("the list of commands above", () => {
  it("covers every export of `./commands` and `./table`", () => {
    const exported = new Set([...Object.keys(commands), ...Object.keys(table)]);
    const covered = new Set([
      ...CASES.map((entry) => entry.name),
      ...Object.keys(NOT_A_COMMAND),
    ]);
    const unanswered = [...exported].filter((name) => !covered.has(name));
    const stale = [...covered].filter((name) => !exported.has(name));

    expect(
      unanswered,
      `exported but not answered for: ${unanswered.join(", ")}\nAdd each to CASES, or to NOT_A_COMMAND with the reason it asks no such question.`
    ).toEqual([]);
    expect(stale, `listed but no longer exported: ${stale.join(", ")}`).toEqual(
      []
    );
  });
});
