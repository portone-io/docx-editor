// @vitest-environment jsdom
/**
 * The look of what takes a control's placeholder's place: the run properties the control gives its
 * contents (§17.5.2.27), and never those of the placeholder.
 */

import type { EditorState } from "prosemirror-state";
import { CellSelection } from "prosemirror-tables";
import type { EditorView } from "prosemirror-view";
import { afterEach, describe, expect, it } from "vitest";
import { documentXmlOf, makeDocx } from "../../__testing__/docx";
import {
  openComposition,
  rangeOfText,
  runCommand,
  select,
} from "../../__testing__/editing";
import { importDocx } from "../../docx/importDocx";
import { docxSchema } from "../../schema";
import { defineClipboardEvent } from "../clipboard/__testing__/clipboardEvent";
import {
  setFontSize,
  toggleBold,
  toggleItalic,
} from "../commands/formatting/editing";
import { undo } from "../commands/historyCommands";
import { createEditorView, editorStateForSession } from "../createEditor";
import { insertPlainText } from "../plainText";
import { docxKeymap } from "./keymap";

defineClipboardEvent();

const GREY = '<w:rStyle w:val="PlaceholderText"/>';
const RED = '<w:b/><w:color w:val="FF0000"/>';
const BLUE = '<w:color w:val="0000FF"/>';
const BOLD_BLUE = `<w:b/><w:bCs/>${BLUE}`;
const PROMPT = "Click here";

const props = (rPr: string) => (rPr ? `<w:rPr>${rPr}</w:rPr>` : "");

const run = (text: string, rPr = "") =>
  `<w:r>${props(rPr)}<w:t xml:space="preserve">${text}</w:t></w:r>`;

/** A control as Word writes one, showing its placeholder unless told otherwise */
const control = (
  content: string,
  rPr = "",
  said = "<w:showingPlcHdr/>",
  id = 5
) =>
  `<w:sdt><w:sdtPr>${props(rPr)}<w:id w:val="${id}"/>` +
  '<w:placeholder><w:docPart w:val="DefaultPlaceholder_-1854013440"/></w:placeholder>' +
  `${said}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;

const paragraph = (content: string, mark = "") =>
  `<w:p><w:pPr>${props(mark)}</w:pPr>${content}</w:p>`;

const prompt = run(PROMPT, GREY);

const cell = (content: string) =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${content}</w:tc>`;

const table = (content: string) =>
  '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>' +
  `<w:tr>${content}</w:tr></w:tbl>`;

function open(body: string) {
  const opened = importDocx(makeDocx(body));
  const state = editorStateForSession(opened);
  const { from, to } = rangeOfText(state.doc, PROMPT);
  return { state: select(state, from, to), session: opened.session };
}

function type(state: EditorState, text: string): EditorState {
  return [...text].reduce(
    (next, char) => next.apply(next.tr.insertText(char)),
    state
  );
}

const emptied = (state: EditorState) =>
  state.apply(state.tr.deleteSelection().scrollIntoView());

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

const inline = (rPr = "", said?: string) =>
  paragraph(run("From ", BLUE) + control(prompt, rPr, said) + run(" on"));

describe("text in place of a control's placeholder", () => {
  it.each([
    ["the control gives its contents", inline(RED), RED],
    ["is found beside a control that gives none", inline(), BLUE],
    ["a line's mark gives", paragraph(control(prompt), RED), RED],
    [
      "a control around paragraphs gives",
      control(paragraph(prompt), RED) + paragraph(""),
      RED,
    ],
    [
      "the mark in a control around paragraphs gives",
      control(paragraph(prompt, BLUE)) + paragraph(""),
      BLUE,
    ],
    [
      "a control around a cell gives",
      table(control(cell(paragraph(prompt)), RED)) + paragraph(""),
      RED,
    ],
    [
      "the innermost of two controls gives",
      paragraph(control(control(prompt, RED), BLUE, undefined, 6)),
      RED,
    ],
    [
      "the outer of two controls gives where the inner gives none",
      paragraph(control(control(prompt), RED, undefined, 6)),
      RED,
    ],
    [
      "a control that goes with the first edit gives",
      inline(RED, "<w:temporary/><w:showingPlcHdr/>"),
      RED,
    ],
  ])("takes the look %s", (_, body, look) => {
    const { state, session } = open(body);
    const ways = [
      type(state, "ab"),
      type(emptied(state), "ab"),
      (() => {
        const view = mount(state);
        insertPlainText(view, "ab");
        return view.state;
      })(),
      (() => {
        const view = mount(state);
        view.pasteText("ab");
        return view.state;
      })(),
      (() => {
        const view = mount(state);
        openComposition(view);
        view.dispatch(view.state.tr.insertText("ab"));
        return view.state;
      })(),
    ];
    for (const written of ways) {
      const xml = documentXmlOf(written.doc, session);
      expect(xml).toContain(run("ab", look));
      expect(xml).not.toContain(GREY);
      expect(xml).not.toContain("showingPlcHdr");
    }
  });

  it("is plain where the control says its contents are", () => {
    const { state, session } = open(
      paragraph(
        run("From ", BLUE) +
          control(prompt).replace("<w:sdtPr>", "<w:sdtPr><w:rPr/>")
      )
    );
    expect(documentXmlOf(type(state, "ab").doc, session)).toContain(run("ab"));
  });

  it.each([
    ["the control's own look", inline(RED), RED],
    ["the look of the text around it", inline(), BLUE],
  ])(
    "covers every line and tab of a plain text paste in %s",
    (_, body, look) => {
      const { state, session } = open(body);
      const pasted = mount(state);
      pasted.pasteText("a\tb\nc");
      const inserted = mount(state);
      insertPlainText(inserted, "a\tb\nc");
      for (const view of [pasted, inserted]) {
        const xml = documentXmlOf(view.state.doc, session);
        const start = xml.indexOf("<w:sdtContent>");
        const written = xml.slice(start, xml.indexOf(run(" on")));
        expect(written.replace(/<[^>]+>/g, "")).toBe("abc");
        expect(
          written.split("<w:r>").filter((part) => !part.startsWith(props(look)))
        ).toEqual(["<w:sdtContent>"]);
      }
    }
  );

  it("keeps the look a rich paste brings", () => {
    const { state, session } = open(inline(RED));
    const view = mount(state);
    view.pasteHTML('<span style="color: #00ff00">ab</span>');
    const xml = documentXmlOf(view.state.doc, session);
    const held = xml.slice(
      xml.indexOf("<w:sdtContent>"),
      xml.indexOf("</w:sdt>")
    );
    expect(held).toMatch(/w:val="00FF00".*>ab</i);
  });

  it("gives way to a format switched on before the text is typed", () => {
    const { state, session } = open(inline(BLUE));
    const bold = runCommand(emptied(state), toggleBold);
    expect(documentXmlOf(type(bold, "ab").doc, session)).toContain(
      run("ab", `<w:b/><w:bCs/>${BLUE}`)
    );
  });

  it.each([
    ["inline", inline(BLUE), BOLD_BLUE],
    ["inline, giving none itself", inline(), BOLD_BLUE],
    [
      "around paragraphs",
      control(paragraph(prompt), BLUE) + paragraph(""),
      BOLD_BLUE,
    ],
    [
      "around a cell",
      table(control(cell(paragraph(prompt)), BLUE)) + paragraph(""),
      BOLD_BLUE,
    ],
  ])(
    "wears a format put on the whole placeholder: a control %s",
    (_, body, look) => {
      const { state, session } = open(body);
      const bold = runCommand(state, toggleBold);
      const opening = `<w:sdt><w:sdtPr>${props(look)}`;
      expect(documentXmlOf(bold.doc, session)).toContain(opening);
      expect(documentXmlOf(bold.doc, session)).toContain("showingPlcHdr");
      for (const written of [type(bold, "ab"), type(emptied(bold), "ab")]) {
        expect(documentXmlOf(written.doc, session)).toContain(run("ab", look));
      }
      expect(runCommand(bold, undo).doc.eq(state.doc)).toBe(true);
      const off = runCommand(bold, toggleBold);
      expect(documentXmlOf(type(off, "ab").doc, session)).toContain(
        run("ab", BLUE)
      );
    }
  );

  it("wears a format put on the line the placeholder stands in", () => {
    const { state, session } = open(inline(BLUE));
    const { from, to } = state.selection;
    const line = select(state, 1, state.doc.child(0).nodeSize - 1);
    const bold = runCommand(line, toggleBold);
    expect(
      documentXmlOf(type(select(bold, from, to), "ab").doc, session)
    ).toContain(run("ab", BOLD_BLUE));
  });

  const HELD =
    '<w:ins w:id="1" w:author="A"/><w:vanish/><w:fitText w:val="2000" w:id="5"/>';

  it.each([
    ["keeps what the control records about its own text", BLUE + HELD, HELD],
    ["leaves a plain look plain once the format is off again", "", ""],
  ])("%s", (_, own, kept) => {
    const { state, session } = open(
      paragraph(
        run("From ", RED) +
          control(prompt).replace("<w:sdtPr>", `<w:sdtPr><w:rPr>${own}</w:rPr>`)
      )
    );
    const italic = runCommand(state, toggleItalic);
    const off = runCommand(italic, toggleItalic);
    for (const formatted of [italic, off]) {
      const xml = documentXmlOf(formatted.doc, session);
      const given = xml.slice(xml.indexOf("<w:sdtPr>"), xml.indexOf("<w:id "));
      for (const child of kept.split(/(?=<)/)) expect(xml).toContain(child);
      expect(given).toContain("<w:rPr");
    }
    expect(documentXmlOf(type(off, "ab").doc, session)).toContain(
      run("ab", own.replace(kept, ""))
    );
  });

  it("wears a format put on its cell in a selection dragged either way", () => {
    const { state, session } = open(
      table(
        cell(paragraph(run("Before"))) +
          control(cell(paragraph(prompt)), BLUE) +
          cell(paragraph(run("After")))
      ).replace(/<w:gridCol [^>]*>/, (column) => column.repeat(3)) +
        paragraph("")
    );
    const cells: number[] = [];
    state.doc.descendants((node, pos) => {
      if (node.type === docxSchema.nodes.tableCell) cells.push(pos);
    });
    const [before = 0, held = 0, after = 0] = cells;
    for (const [anchor, head] of [
      [held, before],
      [before, held],
      [held, after],
      [after, held],
    ] as const) {
      const selection = CellSelection.create(state.doc, anchor, head);
      const bold = runCommand(
        state.apply(state.tr.setSelection(selection)),
        toggleBold
      );
      const { from, to } = state.selection;
      const typed = type(select(bold, from, to), "ab");
      expect(documentXmlOf(typed.doc, session)).toContain(run("ab", BOLD_BLUE));
    }
  });

  it.each([
    [
      "of two runs",
      inline(BLUE).replace(
        prompt,
        run("Click", GREY) + run(" here", `${GREY}<w:i/>`)
      ),
    ],
    [
      "shown by two controls",
      paragraph(control(control(prompt, BLUE), RED, undefined, 6)),
    ],
  ])("wears a format put on a placeholder %s", (_, body) => {
    const opened = importDocx(makeDocx(body));
    const state = editorStateForSession(opened);
    const from = rangeOfText(state.doc, "Click").from;
    const whole = select(state, from, from + PROMPT.length);
    const bold = runCommand(whole, toggleBold);
    const xml = documentXmlOf(type(bold, "ab").doc, opened.session);
    expect(xml).toContain(run("ab", BOLD_BLUE));
    expect(xml.split(props(BOLD_BLUE))).toHaveLength(3);
  });

  it("wears a format the placeholder had in part, or whole, before", () => {
    const { state, session } = open(inline(BLUE));
    const { from, to } = state.selection;
    const word = runCommand(select(state, from, from + 5), toggleBold);
    const whole = runCommand(select(word, from, to), toggleBold);
    expect(documentXmlOf(type(whole, "ab").doc, session)).toContain(
      run("ab", BOLD_BLUE)
    );
    const parts = [from, from + 5, to].flatMap((start, index, ends) => {
      const end = ends[index + 1];
      return end === undefined ? [] : [{ start, end }];
    });
    const sized = parts.reduce(
      (next, { start, end }) =>
        runCommand(select(next, start, end), setFontSize(20)),
      state
    );
    const again = runCommand(select(sized, from, to), setFontSize(20));
    expect(documentXmlOf(type(again, "ab").doc, session)).toMatch(
      /<w:color w:val="0000FF"\/><w:sz w:val="40"\/>.*>ab</
    );
    expect(setFontSize(20)(again)).toBe(false);
  });

  it("goes on after Enter", () => {
    const { state } = open(paragraph(control(prompt, RED)));
    const split = runCommand(type(state, "ab"), docxKeymap.Enter);
    expect(split.doc.child(1).attrs.pPr).toBe(`<w:pPr>${props(RED)}</w:pPr>`);
  });

  it("is taken back by one undo", () => {
    for (const body of [inline(RED), control(paragraph(prompt), RED)]) {
      const { state } = open(body);
      expect(runCommand(type(state, "a"), undo).doc.eq(state.doc)).toBe(true);
      expect(runCommand(emptied(state), undo).doc.eq(state.doc)).toBe(true);
    }
  });
});

describe("what is left as it is", () => {
  it("text over what a control holds that is no placeholder", () => {
    const { state, session } = open(inline(RED, ""));
    expect(documentXmlOf(type(state, "ab").doc, session)).toContain(
      run("ab", GREY)
    );
  });

  it("text typed into the middle of a placeholder, or over part of it", () => {
    const { state, session } = open(inline(RED));
    const { from, to } = state.selection;
    for (const [start, end] of [
      [from + 2, from + 2],
      [from, to - 1],
      [from + 1, to],
    ] as const) {
      const typed = type(select(state, start, end), "x");
      expect(documentXmlOf(typed.doc, session)).toMatch(
        new RegExp(`${GREY}</w:rPr><w:t xml:space="preserve">[^<]*x`)
      );
    }
  });

  it("the control of a placeholder formatted in part", () => {
    const { state, session } = open(inline(BLUE));
    const { from, to } = state.selection;
    for (const [start, end] of [
      [from + 1, to],
      [from, to - 1],
    ] as const) {
      const bold = runCommand(select(state, start, end), toggleBold);
      expect(documentXmlOf(bold.doc, session)).toContain(
        `<w:sdt><w:sdtPr>${props(BLUE)}`
      );
    }
  });

  it("a placeholder with a line left over in its control", () => {
    const { state, session } = open(
      control(paragraph(prompt) + paragraph(run("More", GREY)), RED) +
        paragraph("")
    );
    for (const written of [type(state, "ab"), type(emptied(state), "ab")]) {
      expect(documentXmlOf(written.doc, session)).not.toContain(run("ab", RED));
    }
    expect(emptied(state).storedMarks ?? []).toEqual([]);
  });

  it("text written elsewhere after a part of a placeholder was deleted", () => {
    const { state, session } = open(inline(RED));
    const { from } = state.selection;
    const cut = emptied(select(state, from, from + "Click ".length));
    const written = cut.apply(cut.tr.insertText("HOST", 1));
    const xml = documentXmlOf(written.doc, session);
    expect(xml.split("<w:sdt>")).toHaveLength(2);
    expect(xml).toContain(">HOST");
    expect(xml).not.toContain(run("HOST", GREY));
  });

  it("a run of its own a host writes over a placeholder", () => {
    const { state, session } = open(inline(RED));
    const { from, to } = state.selection;
    const written = state.apply(
      state.tr.replaceWith(from, to, docxSchema.text("ab"))
    );
    expect(documentXmlOf(written.doc, session)).toContain(run("ab"));
  });

  it("a placeholder whose lock shuts it", () => {
    const { state } = open(
      inline(RED, '<w:lock w:val="sdtContentLocked"/><w:showingPlcHdr/>')
    );
    expect(type(state, "ab").doc.eq(state.doc)).toBe(true);
    expect(toggleBold(state)).toBe(false);
  });
});
