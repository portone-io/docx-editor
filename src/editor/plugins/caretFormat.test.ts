// @vitest-environment jsdom
/**
 * What is written into a paragraph showing no character takes the run properties of its paragraph
 * mark (§17.3.1.29).
 */

import type { EditorState } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  documentXmlOf,
  drawingRun,
  inlineDrawingXml,
  makeDocx,
  makeNotesDocx,
  makeStyledDocx,
} from "../../__testing__/docx";
import { openComposition, runCommand, select } from "../../__testing__/editing";
import { importDocx } from "../../docx/importDocx";
import { toggleBold } from "../commands/formatting/editing";
import { activeFontSize } from "../commands/formatting/reading";
import { isBoldActive } from "../commands/formattingCommands";
import { createEditorView, editorStateForSession } from "../createEditor";
import { insertPlainText, insertPlainTextAt } from "../plainText";
import { docxKeymap } from "./keymap";

const LOOK = '<w:b/><w:color w:val="FF0000"/><w:sz w:val="28"/>';

const markedParagraph = (rPr: string, content = "", pPr = "") =>
  `<w:p><w:pPr>${pPr}<w:rPr>${rPr}</w:rPr></w:pPr>${content}</w:p>`;

const plain = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;

const written = (text: string, rPr = LOOK) =>
  `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;

function open(docx: Uint8Array) {
  const opened = importDocx(docx);
  return { state: editorStateForSession(opened), session: opened.session };
}

/** The caret in the last paragraph that holds nothing but what draws nothing */
function inEmptyParagraph(state: EditorState): EditorState {
  let at: number | null = null;
  state.doc.descendants((node, pos) => {
    if (node.isTextblock && node.textContent === "") at = pos + 1;
    return !node.isTextblock;
  });
  if (at === null) throw new Error("no empty paragraph");
  return select(state, at, at);
}

function type(state: EditorState, text: string): EditorState {
  return [...text].reduce(
    (next, char) => next.apply(next.tr.insertText(char)),
    state
  );
}

let mounted: (() => void)[] = [];

afterEach(() => {
  for (const dispose of mounted) dispose();
  mounted = [];
});

function mount(state: EditorState): EditorView {
  const host = document.createElement("div");
  document.body.appendChild(host);
  const view = createEditorView({
    mount: host,
    state,
    onStateChange: () => undefined,
  });
  mounted.push(() => {
    view.destroy();
    host.remove();
  });
  return view;
}

/** A paste the way the browser delivers one, since jsdom has no clipboard of its own */
function paste(view: EditorView, text: string): void {
  const event = new Event("paste", { bubbles: true, cancelable: true });
  const getData = (type: string) => (type === "text/plain" ? text : "");
  Object.defineProperty(event, "clipboardData", {
    value: { getData, files: [], items: [], types: ["text/plain"] },
  });
  view.dom.dispatchEvent(event);
}

describe("a caret in an empty paragraph", () => {
  const table =
    '<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>' +
    `<w:tr><w:tc>${markedParagraph(LOOK)}</w:tc></w:tr></w:tbl>${plain("End")}`;

  it.each([
    ["of the body", plain("Above") + markedParagraph(LOOK)],
    ["in a table cell", table],
    [
      "holding only a bookmark",
      markedParagraph(
        LOOK,
        '<w:bookmarkStart w:id="1" w:name="here"/><w:bookmarkEnd w:id="1"/>'
      ),
    ],
  ])("writes with the properties of the paragraph mark %s", (_, body) => {
    const { state, session } = open(makeDocx(body));
    const caret = inEmptyParagraph(state);
    expect(isBoldActive(caret)).toBe(true);
    expect(activeFontSize(caret)).toEqual({ kind: "size", pt: 14 });

    const typed = type(caret, "ab");
    expect(documentXmlOf(typed.doc, session)).toContain(written("ab"));
  });

  it("writes with them where the document opens on it, once it has the focus", () => {
    const { state, session } = open(
      makeDocx(markedParagraph(LOOK) + plain("Below"))
    );
    const filled = state.apply(state.tr.insertText("X", 5));
    expect(documentXmlOf(filled.doc, session)).toContain(
      '<w:p><w:r><w:t xml:space="preserve">BeXlow</w:t></w:r></w:p>'
    );

    const composing = mount(state);
    vi.spyOn(composing, "composing", "get").mockReturnValue(true);
    composing.dom.dispatchEvent(new FocusEvent("focus"));
    expect(composing.state.storedMarks).toBeNull();

    const view = mount(state);
    view.dom.dispatchEvent(new FocusEvent("focus"));
    expect(view.state.storedMarks).not.toBeNull();
    expect(isBoldActive(view.state)).toBe(true);
    expect(documentXmlOf(type(view.state, "ab").doc, session)).toContain(
      written("ab")
    );
  });

  it("lays them over what the paragraph style says", () => {
    const { state } = open(
      makeStyledDocx(
        markedParagraph('<w:sz w:val="28"/>', "", '<w:pStyle w:val="Lead"/>'),
        '<w:style w:type="paragraph" w:styleId="Lead"><w:name w:val="Lead"/>' +
          '<w:rPr><w:b/><w:sz w:val="40"/></w:rPr></w:style>'
      )
    );
    const caret = inEmptyParagraph(state);
    expect(isBoldActive(caret)).toBe(true);
    expect(activeFontSize(caret)).toEqual({ kind: "size", pt: 14 });
  });

  it("lays them over what the table style says about the cell", () => {
    const { state } = open(
      makeStyledDocx(
        '<w:tbl><w:tblPr><w:tblStyle w:val="Grid"/><w:tblLook w:firstRow="1"/></w:tblPr>' +
          '<w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>' +
          `<w:tr><w:tc>${markedParagraph('<w:sz w:val="28"/>')}</w:tc></w:tr></w:tbl>${plain("End")}`,
        '<w:style w:type="table" w:styleId="Grid"><w:name w:val="Grid"/>' +
          '<w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style>'
      )
    );
    const caret = inEmptyParagraph(state);
    expect(isBoldActive(caret)).toBe(true);
    expect(activeFontSize(caret)).toEqual({ kind: "size", pt: 14 });
  });

  it("leaves behind what is the mark's own", () => {
    const { state, session } = open(
      makeDocx(
        markedParagraph(
          '<w:ins w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"/><w:i/>' +
            '<w:vanish/><w:fitText w:val="2000" w:id="5"/><w:specVanish/>' +
            '<w:rPrChange w:id="2" w:author="A" w:date="2026-01-01T00:00:00Z"><w:rPr/></w:rPrChange>'
        )
      )
    );
    const typed = type(inEmptyParagraph(state), "ab");
    expect(documentXmlOf(typed.doc, session)).toContain(
      written("ab", "<w:i/>")
    );
  });

  it("lets an empty run it can fill speak first", () => {
    const { state, session } = open(
      makeDocx(markedParagraph(LOOK, "<w:r><w:rPr><w:i/></w:rPr></w:r>"))
    );
    const typed = type(inEmptyParagraph(state), "ab");
    expect(documentXmlOf(typed.doc, session)).toContain(
      written("ab", "<w:i/>")
    );
  });

  it("keeps a format switched on there", () => {
    const { state, session } = open(makeDocx(markedParagraph("<w:i/>")));
    const bold = runCommand(inEmptyParagraph(state), toggleBold);
    expect(documentXmlOf(type(bold, "ab").doc, session)).toContain(
      written("ab", "<w:b/><w:bCs/><w:i/>")
    );
  });

  it("writes with them again after the caret left and came back", () => {
    const { state, session } = open(
      makeDocx(plain("Above") + markedParagraph(LOOK))
    );
    const back = inEmptyParagraph(select(inEmptyParagraph(state), 2, 2));
    expect(documentXmlOf(type(back, "ab").doc, session)).toContain(
      written("ab")
    );
  });
});

describe("a caret behind what wears a look that is not the text's", () => {
  const LINE = "<w:i/>";
  const looks = [
    ["a link", `<w:hyperlink w:anchor="here">${written("link")}</w:hyperlink>`],
    [
      "a placeholder",
      '<w:sdt><w:sdtPr><w:id w:val="5"/><w:showingPlcHdr/></w:sdtPr>' +
        `<w:sdtContent>${written("Click here")}</w:sdtContent></w:sdt>`,
    ],
    [
      "a note's number",
      `<w:r><w:rPr>${LOOK}</w:rPr><w:footnoteReference w:id="2"/></w:r>`,
    ],
    [
      "a comment's reference",
      `<w:r><w:rPr>${LOOK}</w:rPr><w:commentReference w:id="0"/></w:r>`,
    ],
    [
      "the number a note opens with",
      `<w:r><w:rPr>${LOOK}</w:rPr><w:footnoteRef/></w:r>`,
    ],
  ];

  function atLineEnd(content: string) {
    const opened = open(makeNotesDocx(`<w:p>${content}</w:p>`));
    const end = opened.state.doc.child(0).nodeSize - 1;
    return { ...opened, state: select(opened.state, end, end) };
  }

  it.each(looks)("writes in the look of the text before %s", (_, content) => {
    const { state, session } = atLineEnd(written("line", LINE) + content);
    expect(isBoldActive(state)).toBe(false);
    expect(documentXmlOf(type(state, ".").doc, session)).toContain(
      written(".", LINE)
    );
  });

  it.each(looks)("writes plainly behind %s alone", (_, content) => {
    const { state, session } = atLineEnd(content);
    expect(documentXmlOf(type(state, ".").doc, session)).toContain(
      '<w:r><w:t xml:space="preserve">.</w:t></w:r>'
    );
  });

  it.each([
    ["an image", drawingRun(inlineDrawingXml())],
    ["a field", `<w:fldSimple w:instr=" PAGE ">${written("1")}</w:fldSimple>`],
    ["a page break", '<w:r><w:br w:type="page"/></w:r>'],
    [
      "a symbol",
      `<w:r><w:rPr>${LOOK}</w:rPr><w:sym w:font="Wingdings" w:char="F0FC"/></w:r>`,
    ],
  ])("writes in the look of the text before %s", (_, content) => {
    const { state, session } = atLineEnd(written("line", LINE) + content);
    expect(documentXmlOf(type(state, ".").doc, session)).toContain(
      written(".", LINE)
    );
    const split = runCommand(state, docxKeymap.Enter);
    expect(split.doc.child(1).attrs.pPr).toBe(
      `<w:pPr><w:rPr>${LINE}</w:rPr></w:pPr>`
    );
  });

  it("writes in the look of a symbol where the line has no text", () => {
    const { state } = atLineEnd(
      `<w:r><w:rPr>${LOOK}</w:rPr><w:sym w:font="Wingdings" w:char="F0FC"/></w:r>`
    );
    expect(isBoldActive(state)).toBe(true);
  });

  it("writes in the link's look inside the link, between two of its runs", () => {
    const link = `${written("one")}${written("two", LINE)}`;
    const { state } = atLineEnd(
      `<w:hyperlink w:anchor="here">${link}</w:hyperlink>`
    );
    expect(isBoldActive(select(state, 4, 4))).toBe(true);
    expect(isBoldActive(state)).toBe(false);
  });
});

describe("other ways of writing into an empty paragraph", () => {
  const body = plain("Above") + markedParagraph(LOOK);

  it("gives pasted plain text the properties of the mark", () => {
    const { state, session } = open(makeDocx(body));
    const view = mount(inEmptyParagraph(state));
    paste(view, "one\ttwo");
    expect(documentXmlOf(view.state.doc, session)).toContain(
      written('one</w:t><w:tab/><w:t xml:space="preserve">two')
    );
  });

  it("gives pasted plain text a format switched on at the caret", () => {
    const { state, session } = open(makeDocx(plain("Above")));
    const view = mount(runCommand(select(state, 6, 6), toggleBold));
    paste(view, "ab");
    expect(documentXmlOf(view.state.doc, session)).toContain(
      written("ab", "<w:b/><w:bCs/>")
    );
  });

  it("gives them to plain text put in at the caret or at a position", () => {
    const { state, session } = open(makeDocx(body));
    const caret = inEmptyParagraph(state);
    const atCaret = mount(caret);
    insertPlainText(atCaret, "ab");
    const elsewhere = mount(select(state, 2, 2));
    const at = caret.selection.from;
    insertPlainTextAt(elsewhere, "ab", at, at);
    for (const view of [atCaret, elsewhere]) {
      expect(documentXmlOf(view.state.doc, session)).toContain(written("ab"));
    }
  });

  it("leaves a format switched on at the caret out of text put in elsewhere", () => {
    const { state, session } = open(makeDocx(plain("Above") + plain("Below")));
    const view = mount(runCommand(select(state, 6, 6), toggleBold));
    insertPlainTextAt(view, "ab", 10, 10);
    expect(documentXmlOf(view.state.doc, session)).toContain(
      '<w:r><w:t xml:space="preserve">Beablow</w:t></w:r>'
    );
  });

  it("hands them to a composition", () => {
    const { state, session } = open(makeDocx(body));
    const view = mount(inEmptyParagraph(state));
    openComposition(view);
    view.dispatch(view.state.tr.insertText("한"));
    expect(documentXmlOf(view.state.doc, session)).toContain(written("한"));
  });
});
