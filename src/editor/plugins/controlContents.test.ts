// @vitest-environment jsdom
/**
 * An inline content control kept through an edit of everything it holds.
 *
 * Each case edits through a state built the way the editor builds one, so the transaction this
 * plugin appends is judged by the guards exactly as it is on screen, and the export is read back
 * to see the control where the file needs it: its tag and its id around the new text.
 */

import type { Mark, Node as PMNode } from "prosemirror-model";
import { Fragment, Slice } from "prosemirror-model";
import { type EditorState, TextSelection } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";
import { afterEach, beforeAll, describe, expect, it, vi } from "vitest";
import { drawnFile, END, START } from "../../__testing__/bookmarks";
import { documentXmlOf, makeDocx } from "../../__testing__/docx";
import {
  openComposition,
  rangeOfText,
  runCommand,
  select,
} from "../../__testing__/editing";
import { importDocx } from "../../docx/importDocx";
import { docxSchema } from "../../schema";
import { wrappersOf } from "../../schema/wrappers";
import { defineClipboardEvent } from "../clipboard/__testing__/clipboardEvent";
import { toggleBold } from "../commands/formattingCommands";
import { redo, undo } from "../commands/historyCommands";
import { createEditorView, editorStateForSession } from "../createEditor";
import { documentOf } from "../editorDocument";
import { keepEmptiedControls } from "./controlContents";
import { docxKeymap } from "./keymap";

const run = (text: string) =>
  `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;

const boldRun = (text: string) =>
  `<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;

/** A run holding nothing but its properties, which a word processor leaves at a paragraph's end */
const EMPTY_RUN = '<w:r><w:rPr><w:rtl w:val="0"/></w:rPr></w:r>';

const PLACEHOLDER = "[    ]";

function control(
  content: string,
  { id = 5, tag = "PERIOD", props = "" } = {}
): string {
  return (
    `<w:sdt><w:sdtPr><w:alias w:val="${tag}"/><w:tag w:val="${tag}"/>` +
    `<w:id w:val="${id}"/>${props}<w:text/></w:sdtPr>` +
    `<w:sdtContent>${content}</w:sdtContent></w:sdt>`
  );
}

const lock = (val: string) => `<w:lock w:val="${val}"/>`;

/** Text, the control, then text again, in one paragraph */
const BETWEEN = (props = "") =>
  `<w:p>${run("From ")}${control(run(PLACEHOLDER), { props })}${run(" on")}</w:p>`;

/** The control as the whole of its paragraph, an empty run standing after it */
const ALONE = `<w:p>${control(run(PLACEHOLDER))}${EMPTY_RUN}</w:p>`;

interface Opened {
  state: EditorState;
  session: ReturnType<typeof importDocx>["session"];
}

function open(body: string): Opened {
  const opened = importDocx(makeDocx(body));
  return { state: editorStateForSession(opened), session: opened.session };
}

function controlsOf(node: PMNode): readonly Mark[] {
  return wrappersOf(node, docxSchema.marks.sdt);
}

/** The text the document's inline controls hold, one entry per control */
function controlTexts(doc: PMNode): string[] {
  const texts = new Map<Mark, string>();
  doc.descendants((node) => {
    if (!node.isText) return true;
    for (const mark of controlsOf(node)) {
      const known = [...texts.keys()].find((other) => other.eq(mark));
      const key = known ?? mark;
      texts.set(key, (texts.get(key) ?? "") + (node.text ?? ""));
    }
    return true;
  });
  return [...texts.values()];
}

function emptyControls(doc: PMNode): PMNode[] {
  const found: PMNode[] = [];
  doc.descendants((node) => {
    if (node.type.name === "sdtEmptyInline") found.push(node);
    return true;
  });
  return found;
}

/** The stretch the placeholder covers, which is the whole of the control */
function placeholder(doc: PMNode): { from: number; to: number } {
  return rangeOfText(doc, PLACEHOLDER);
}

function overPlaceholder(state: EditorState): EditorState {
  const { from, to } = placeholder(state.doc);
  return select(state, from, to);
}

/** Types each character at the selection, one transaction each, the way a keyboard does */
function type(state: EditorState, text: string): EditorState {
  let next = state;
  for (const char of text) next = next.apply(next.tr.insertText(char));
  return next;
}

/** The exported `w:sdt` carrying this tag, whole */
function exportedControl(opened: Opened, doc: PMNode, tag = "PERIOD"): string {
  const xml = documentXmlOf(doc, opened.session);
  const found = xml
    .split("<w:sdt>")
    .slice(1)
    .map((part) => `<w:sdt>${part.slice(0, part.indexOf("</w:sdt>"))}</w:sdt>`)
    .find((part) => part.includes(`<w:tag w:val="${tag}"/>`));
  if (found === undefined) throw new Error(`no control tagged ${tag}`);
  return found;
}

describe("typing over everything a control holds", () => {
  it("writes the text into the control, which goes out with its tag and id", () => {
    const opened = open(BETWEEN());
    const typed = type(overPlaceholder(opened.state), "2026");

    expect(controlTexts(typed.doc)).toEqual(["2026"]);
    expect(typed.doc.textContent).toBe("From 2026 on");
    const exported = exportedControl(opened, typed.doc);
    expect(exported).toContain('<w:id w:val="5"/>');
    expect(exported).toContain(">2026</w:t>");
  });

  it("reads a selection made from the end back to the start the same way", () => {
    const opened = open(BETWEEN());
    const { from, to } = placeholder(opened.state.doc);
    const typed = type(select(opened.state, to, from), "12");

    expect(controlTexts(typed.doc)).toEqual(["12"]);
  });

  it("sets aside what draws nothing past the control, as a triple click selects it", () => {
    const opened = open(ALONE);
    const paragraph = opened.state.doc.child(0);
    const typed = type(
      select(opened.state, 1, 1 + paragraph.content.size),
      "12"
    );

    expect(controlTexts(typed.doc)).toEqual(["12"]);
    expect(exportedControl(opened, typed.doc)).toContain(">12</w:t>");
  });

  it("keeps the text typed over the end of the control inside it", () => {
    const opened = open(BETWEEN());
    const { from, to } = placeholder(opened.state.doc);
    const typed = type(select(opened.state, from + 1, to), "1]");

    expect(controlTexts(typed.doc)).toEqual(["[1]"]);
  });

  it("keeps the formatting the replaced text wore", () => {
    const opened = open(
      `<w:p>${control(boldRun(PLACEHOLDER))}${run(" after")}</w:p>`
    );
    const typed = type(overPlaceholder(opened.state), "12");

    expect(exportedControl(opened, typed.doc)).toContain("<w:b/>");
  });

  it("types beside a control the caret was put against rather than into it", () => {
    const opened = open(BETWEEN());
    const typed = type(
      select(opened.state, placeholder(opened.state.doc).to),
      "x"
    );

    expect(controlTexts(typed.doc)).toEqual([PLACEHOLDER]);
    expect(typed.doc.textContent).toBe(`From ${PLACEHOLDER}x on`);
  });

  it("stops writing into the control once the caret moves", () => {
    const opened = open(BETWEEN());
    const typed = type(overPlaceholder(opened.state), "1");
    const end = typed.selection.from;
    const moved = select(select(typed, end - 1), end);

    expect(controlTexts(type(moved, "x").doc)).toEqual(["1"]);
  });

  it("is taken back by one undo", () => {
    const opened = open(BETWEEN());
    const typed = type(overPlaceholder(opened.state), "1");

    let undone: EditorState | null = null;
    undo(typed, (tr) => {
      undone = typed.apply(tr);
    });
    expect(undone).not.toBeNull();
    expect((undone as EditorState | null)?.doc.eq(opened.state.doc)).toBe(true);
  });
});

describe("pasting over everything a control holds", () => {
  it("puts the pasted text inside the control", () => {
    const opened = open(BETWEEN());
    const state = overPlaceholder(opened.state);
    const pasted = state.apply(
      state.tr.replaceSelection(
        new Slice(Fragment.from(docxSchema.text("2026-10-01")), 0, 0)
      )
    );

    expect(controlTexts(pasted.doc)).toEqual(["2026-10-01"]);
  });
});

describe("deleting everything a control holds", () => {
  it("leaves the control standing with nothing inside it", () => {
    const opened = open(BETWEEN());
    const state = overPlaceholder(opened.state);
    const deleted = state.apply(state.tr.deleteSelection());

    expect(deleted.doc.textContent).toBe("From  on");
    expect(emptyControls(deleted.doc)).toHaveLength(1);
    const exported = exportedControl(opened, deleted.doc);
    expect(exported).toContain('<w:id w:val="5"/>');
    expect(exported).not.toMatch(/<w:t[ >]/);
  });

  it("does the same where the last character goes on its own", () => {
    const opened = open(
      `<w:p>${run("From ")}${control(run("1"))}${run(" on")}</w:p>`
    );
    const at = rangeOfText(opened.state.doc, "1").from;
    const state = select(opened.state, at + 1);
    const deleted = state.apply(state.tr.delete(at, at + 1));

    expect(emptyControls(deleted.doc)).toHaveLength(1);
  });

  it("writes what is typed next back into the control, formatted as before", () => {
    const opened = open(
      `<w:p>${run("From ")}${control(boldRun(PLACEHOLDER))}${run(" on")}</w:p>`
    );
    const state = overPlaceholder(opened.state);
    const typed = type(state.apply(state.tr.deleteSelection()), "12");

    expect(emptyControls(typed.doc)).toHaveLength(0);
    expect(controlTexts(typed.doc)).toEqual(["12"]);
    expect(exportedControl(opened, typed.doc)).toContain("<w:b/>");
  });

  it("moves the control along with its text when the text is dragged away", () => {
    const opened = open(BETWEEN());
    const { from, to } = placeholder(opened.state.doc);
    const slice = opened.state.doc.slice(from, to);
    const tr = opened.state.tr.delete(from, to);
    tr.insert(tr.mapping.map(1), slice.content);
    const moved = opened.state.apply(tr);

    expect(emptyControls(moved.doc)).toHaveLength(0);
    expect(controlTexts(moved.doc)).toEqual([PLACEHOLDER]);
  });
});

describe("a selection reaching past the control", () => {
  it("takes the control away with the text beside it", () => {
    const opened = open(BETWEEN());
    const { from, to } = placeholder(opened.state.doc);
    const typed = type(select(opened.state, from - 1, to + 1), "x");

    expect(controlTexts(typed.doc)).toEqual([]);
    expect(emptyControls(typed.doc)).toHaveLength(0);
    expect(typed.doc.textContent).toBe("Fromxon");
  });

  it("is refused where the control is locked against deletion", () => {
    const opened = open(BETWEEN(lock("sdtLocked")));
    const { from, to } = placeholder(opened.state.doc);
    const typed = type(select(opened.state, from - 1, to + 1), "x");

    expect(typed.doc.eq(opened.state.doc)).toBe(true);
  });
});

/**
 * What each `w:lock` value makes of writing over everything the control holds: its contents where
 * they may be edited, the control itself where they may not (`schema/locks`).
 */
const LOCKS = [
  { val: "sdtLocked", written: true, removed: false },
  { val: "contentLocked", written: false, removed: true },
  { val: "sdtContentLocked", written: false, removed: false },
] as const;

describe.each(LOCKS)(
  "a control whose lock reads $val",
  ({ val, written, removed }) => {
    it(`takes the text typed over it: ${written}`, () => {
      const opened = open(BETWEEN(lock(val)));
      const typed = type(overPlaceholder(opened.state), "12");

      expect(controlTexts(typed.doc)).toEqual(
        written ? ["12"] : removed ? [] : [PLACEHOLDER]
      );
    });

    it(`is emptied rather than removed by a deletion: ${written}`, () => {
      const opened = open(BETWEEN(lock(val)));
      const state = overPlaceholder(opened.state);
      const deleted = state.apply(state.tr.deleteSelection());

      expect(emptyControls(deleted.doc)).toHaveLength(written ? 1 : 0);
      expect(controlTexts(deleted.doc)).toEqual(
        written || removed ? [] : [PLACEHOLDER]
      );
    });
  }
);

describe("what the control says about outliving an edit", () => {
  it("drops the placeholder flag once the text is written over", () => {
    const opened = open(BETWEEN("<w:showingPlcHdr/>"));
    const typed = type(overPlaceholder(opened.state), "12");

    const exported = exportedControl(opened, typed.doc);
    expect(exported).toContain(">12</w:t>");
    expect(exported).not.toContain("showingPlcHdr");
  });

  it("lets a temporary control go with the edit, written over or emptied", () => {
    const opened = open(BETWEEN("<w:temporary/>"));
    const state = overPlaceholder(opened.state);
    const typed = type(state, "12");
    const deleted = state.apply(state.tr.deleteSelection());

    expect(controlTexts(typed.doc)).toEqual([]);
    expect(typed.doc.textContent).toBe("From 12 on");
    expect(controlTexts(deleted.doc)).toEqual([]);
    expect(emptyControls(deleted.doc)).toHaveLength(0);
  });
});

describe("a control standing inside another", () => {
  const DATE = control(run(PLACEHOLDER), { id: 6, tag: "DATE" });

  it("keeps both where the inner one is written over, and the outer holds text beside it", () => {
    const opened = open(
      `<w:p>${control(run("On ") + DATE, { tag: "CLAUSE" })}</w:p>`
    );
    const typed = type(overPlaceholder(opened.state), "12");

    expect(controlTexts(typed.doc).sort()).toEqual(["12", "On 12"]);
    expect(exportedControl(opened, typed.doc, "DATE")).toContain(">12</w:t>");
  });
});

let mounted: (() => void)[] = [];

afterEach(() => {
  for (const dispose of mounted) dispose();
  mounted = [];
});

function openEditor(body: string): EditorView {
  const mount = document.createElement("div");
  document.body.appendChild(mount);
  const view = createEditorView({
    mount,
    state: open(body).state,
    onStateChange: () => undefined,
  });
  mounted.push(() => {
    view.destroy();
    mount.remove();
  });
  return view;
}

function overHint(body: string): EditorView {
  const view = openEditor(body);
  const { from, to } = placeholder(view.state.doc);
  view.dispatch(
    view.state.tr.setSelection(TextSelection.create(view.state.doc, from, to))
  );
  return view;
}

/** Composes one word the way ProseMirror reports it, each syllable in place of the one before */
function compose(
  view: EditorView,
  id: number,
  syllables: readonly string[],
  pause = 0
): void {
  openComposition(view);
  const opened = Date.now();
  syllables.forEach((syllable, index) => {
    const { tr, selection } = view.state;
    const { length } = syllables[index - 1] ?? "";
    view.dispatch(
      tr
        .insertText(syllable, selection.from - length, selection.from)
        .setMeta("composition", id)
        .setTime(opened + pause)
    );
  });
}

describe("a composition opening over everything a control holds", () => {
  it("opens inside the control, which the text it composes then fills", () => {
    const view = openEditor(BETWEEN());
    const { from, to } = placeholder(view.state.doc);
    view.dispatch(
      view.state.tr.setSelection(TextSelection.create(view.state.doc, from, to))
    );

    openComposition(view);
    // The composition opens with the control among the marks it writes with
    const stored = view.state.storedMarks ?? [];
    expect(stored.some((mark) => mark.type === docxSchema.marks.sdt)).toBe(
      true
    );

    view.dispatch(view.state.tr.insertText("가"));
    expect(controlTexts(view.state.doc)).toEqual(["가"]);
    expect(emptyControls(view.state.doc)).toHaveLength(0);
  });

  it("writes the next syllable into the control the caret is still writing into", () => {
    const view = openEditor(BETWEEN());
    const { from, to } = placeholder(view.state.doc);
    view.dispatch(
      view.state.tr.setSelection(TextSelection.create(view.state.doc, from, to))
    );
    view.dispatch(view.state.tr.insertText("가"));
    // No marks are stored for the caret a syllable leaves, so the control is not among them
    expect(view.state.storedMarks).toBeNull();

    openComposition(view);
    view.dispatch(view.state.tr.insertText("나"));
    expect(controlTexts(view.state.doc)).toEqual(["가나"]);
  });
});

describe("a bookmark around a control", () => {
  const MARKED = (...content: string[]) =>
    `<w:p>${run("a")}${START(1)}${content.join("")}${END(1)}${run("z")}</w:p>`;

  beforeAll(defineClipboardEvent);

  const FILLS: readonly [string, (view: EditorView) => void][] = [
    ["typing", (view) => view.dispatch(view.state.tr.insertText("각"))],
    ["a composition", (view) => compose(view, 1, ["ㄱ", "가", "각"])],
    [
      "Backspace and typing",
      (view) => {
        docxKeymap.Backspace(view.state, view.dispatch);
        view.dispatch(view.state.tr.insertText("각"));
      },
    ],
    [
      "Backspace and a composition",
      (view) => {
        docxKeymap.Backspace(view.state, view.dispatch);
        compose(view, 1, ["ㄱ", "가", "각"]);
      },
    ],
    ["a paste", (view) => view.pasteText("각")],
  ];

  it.each(FILLS)("stays around it through %s", (_how, fill) => {
    for (const [content, filled] of [
      [control(run(PLACEHOLDER)), "a[1{각}1]z"],
      [control(control(run(PLACEHOLDER), { id: 6 })), "a[1{{각}}1]z"],
    ]) {
      const view = overHint(MARKED(content));
      const before = view.state.doc;
      const { session } = documentOf(view.state);
      fill(view);
      expect(session && drawnFile(view.state.doc, session)).toBe(filled);

      while (undo(view.state, view.dispatch));
      expect(view.state.doc.eq(before)).toBe(true);
    }
  });

  it("is taken back with a composition in one undo", () => {
    const view = overHint(MARKED(control(run(PLACEHOLDER))));
    const before = view.state.doc;
    compose(view, 1, ["ㄱ", "가", "각"]);
    undo(view.state, view.dispatch);
    expect(view.state.doc.eq(before)).toBe(true);
  });
});

describe("taking back a composition over everything a control holds", () => {
  const aroundParagraph = (content: string) =>
    '<w:sdt><w:sdtPr><w:id w:val="7"/><w:showingPlcHdr/></w:sdtPr>' +
    `<w:sdtContent>${content}</w:sdtContent></w:sdt>`;

  /** Longer than the history waits before it starts a step of its own */
  const PAUSE = 700;

  /** Ordinary text, which every control is held against, then the controls */
  const BODIES: Readonly<Record<string, string>> = {
    "ordinary text": `<w:p>${run("From ")}${boldRun(PLACEHOLDER)}${run(" on")}</w:p>`,
    "a control": BETWEEN("<w:showingPlcHdr/>"),
    "a control locked against deletion": BETWEEN(lock("sdtLocked")),
    "a control inside another": `<w:p>${control(control(run(PLACEHOLDER)), { id: 6 })}</w:p>`,
    "a control inside a temporary one": `<w:p>${control(
      control(run(PLACEHOLDER)),
      { id: 6, props: "<w:temporary/>" }
    )}</w:p>`,
    "a control around a paragraph": aroundParagraph(
      `<w:p>${run(PLACEHOLDER)}</w:p>`
    ),
    "a control in a control around a paragraph": aroundParagraph(ALONE),
  };

  /** The documents each undo gives, then the ones each redo gives */
  function history(view: EditorView): { undone: PMNode[]; redone: PMNode[] } {
    const undone: PMNode[] = [];
    const redone: PMNode[] = [];
    while (undo(view.state, (tr) => view.dispatch(tr))) {
      undone.push(view.state.doc);
    }
    while (redo(view.state, (tr) => view.dispatch(tr))) {
      redone.push(view.state.doc);
    }
    return { undone, redone };
  }

  function expectSteps(view: EditorView, opened: PMNode, steps: number): void {
    const written = view.state.doc;
    const { undone, redone } = history(view);
    expect(undone).toHaveLength(steps);
    expect(undone.at(-1)?.eq(opened)).toBe(true);
    expect(redone).toHaveLength(steps);
    expect(redone.at(-1)?.eq(written)).toBe(true);
  }

  const over = Object.entries(BODIES);

  it.each(over)("takes one undo and one redo over %s", (_name, body) => {
    const view = overHint(body);
    const opened = view.state.doc;
    compose(view, 1, ["ㅎ", "하", "한"]);
    expect(view.state.doc.textContent).toContain("한");
    expectSteps(view, opened, 1);
  });

  it.each(over)("takes the next word with it over %s", (_name, body) => {
    const view = overHint(body);
    const opened = view.state.doc;
    compose(view, 1, ["ㅎ", "한"]);
    compose(view, 2, ["ㄱ", "글"]);
    expect(view.state.doc.textContent).toContain("한글");
    expectSteps(view, opened, 1);
  });

  it.each(over)(
    "parts the composition from the deletion after a pause over %s",
    (_name, body) => {
      const view = overHint(body);
      const opened = view.state.doc;
      compose(view, 1, ["ㅎ", "한"], PAUSE);
      expectSteps(view, opened, 2);
    }
  );

  it.each(over)(
    "takes one undo when nothing is left of it over %s",
    (_name, body) => {
      const view = overHint(body);
      const opened = view.state.doc;
      compose(view, 1, ["ㅎ", ""]);
      expectSteps(view, opened, 1);
    }
  );

  it("comes off and goes back on whole while it is still open", () => {
    const view = overHint(BETWEEN("<w:showingPlcHdr/>"));
    const opened = view.state.doc;
    compose(view, 1, ["ㅎ", "하"]);
    undo(view.state, (tr) => view.dispatch(tr));
    expect(view.state.doc.eq(opened)).toBe(true);
    redo(view.state, (tr) => view.dispatch(tr));
    expect(controlTexts(view.state.doc)).toEqual(["하"]);
  });

  it("stands both controls again in the deletion alone where one holds the other", () => {
    const { state } = open(BODIES["a control inside another"] ?? "");
    const { from, to } = placeholder(state.doc);
    const deletion = keepEmptiedControls(state.tr.delete(from, to), state);

    const { state: kept, transactions } = state.applyTransaction(deletion);
    expect(transactions.filter((tr) => tr.docChanged)).toHaveLength(1);
    const stored = kept.storedMarks ?? [];
    expect(
      stored.filter((mark) => mark.type === docxSchema.marks.sdt)
    ).toHaveLength(2);
  });

  it("leaves the control where it stood after a deletion made in several steps", () => {
    const { state } = open(BETWEEN());
    const { from, to } = placeholder(state.doc);
    const deletion = () => state.tr.delete(1, 4).delete(from - 3, to - 3);

    const kept = keepEmptiedControls(deletion(), state);
    expect(emptyControls(kept.doc)).toHaveLength(1);
    expect(kept.doc.eq(state.apply(deletion()).doc)).toBe(true);
  });
});

describe("a composition over a control inside another", () => {
  const HINT = "<w:showingPlcHdr/>";
  const TEMPORARY = "<w:temporary/>";
  const HELD = boldRun(PLACEHOLDER);

  /** Controls inside one another, each given by its properties, outermost first */
  const nested = (...props: readonly string[]) =>
    props.reduceRight(
      (content, prop, id) =>
        `<w:sdt><w:sdtPr><w:id w:val="${id}"/>${prop}</w:sdtPr>` +
        `<w:sdtContent>${content}</w:sdtContent></w:sdt>`,
      HELD
    );
  const between = (content: string) =>
    `<w:p>${run("From ")}${content}${run(" on")}</w:p>`;

  it.each<[string, string]>([
    ["both showing a placeholder", nested(HINT, HINT)],
    ["three deep", nested(HINT, HINT, HINT)],
    ["the outer one showing a placeholder", nested(HINT, "")],
    ["the inner one showing a placeholder", nested("", HINT)],
    ["the outer one temporary", nested(TEMPORARY + HINT, HINT)],
    ["the inner one temporary", nested(HINT, TEMPORARY + HINT)],
    ["the middle one temporary", nested(HINT, TEMPORARY, HINT)],
    ["the outer one locked", nested(lock("sdtLocked") + HINT, HINT)],
    ["the inner one locked", nested(HINT, lock("sdtLocked") + HINT)],
    [
      "text beside the inner one",
      control(run("On ") + nested(HINT), { props: HINT }).replace(
        "<w:text/>",
        ""
      ),
    ],
  ])("leaves what typing leaves, with %s", (_name, content) => {
    const body = between(content);
    const opened = open(body);
    const typed = type(overPlaceholder(opened.state), "한글");

    const view = overHint(body);
    const before = view.state.doc;
    compose(view, 1, ["ㅎ", "한"]);
    compose(view, 2, ["ㄱ", "글"]);

    // Typed letters may go out in elements of their own inside the one run
    const xml = (doc: PMNode) =>
      documentXmlOf(doc, opened.session).replaceAll(
        '</w:t><w:t xml:space="preserve">',
        ""
      );
    const written = xml(view.state.doc);
    expect(written).toBe(xml(typed.doc));
    expect(written).not.toContain("showingPlcHdr");
    expect(undo(view.state, (tr) => view.dispatch(tr))).toBe(true);
    expect(view.state.doc.eq(before)).toBe(true);
  });

  it("writes into both where the outer one is a group, with its marks dropped or not", () => {
    const { state } = open(between(nested("<w:group/>", HINT)));
    const emptied = overPlaceholder(state);
    const deleted = emptied.apply(emptied.tr.deleteSelection());
    const dropped = deleted.apply(deleted.tr.setStoredMarks(null));

    for (const caret of [deleted, dropped]) {
      expect(controlTexts(type(caret, "new").doc)).toEqual(["new", "new"]);
    }
  });

  it("leaves off a format switched off beside the emptied control", () => {
    const opened = open(between(control(boldRun(PLACEHOLDER))));
    const emptied = overPlaceholder(opened.state);
    const deleted = emptied.apply(emptied.tr.deleteSelection());
    const { doc } = type(runCommand(deleted, toggleBold), "new");

    expect(controlTexts(doc)).toEqual(["new"]);
    expect(documentXmlOf(doc, opened.session)).not.toContain("<w:b/>");
  });

  it("puts text pasted over the emptied inner one in both", () => {
    const { state } = open(between(nested(HINT, HINT)));
    const emptied = overPlaceholder(state);
    const deleted = emptied.apply(emptied.tr.deleteSelection());
    const pasted = new Slice(Fragment.from(docxSchema.text("new")), 0, 0);

    const { doc } = deleted.apply(deleted.tr.replaceSelection(pasted));
    expect(controlTexts(doc)).toEqual(["new", "new"]);
  });
});

describe("composing again after a composition erased back to nothing", () => {
  /** The composition events `view.composing` follows */
  function composition(view: EditorView, type: string): void {
    view.dom.dispatchEvent(new CompositionEvent(type, { bubbles: true }));
  }

  /** Where the browser holds the caret beside a control drawing nothing: in the text before it */
  function caretBefore(view: EditorView, pointer = false): void {
    let at = -1;
    view.state.doc.descendants((node, pos) => {
      if (node.type.name === "sdtEmptyInline") at = pos;
    });
    const tr = view.state.tr.setSelection(
      TextSelection.create(view.state.doc, at)
    );
    view.dispatch(pointer ? tr.setMeta("pointer", true) : tr);
  }

  function erased(body = BETWEEN("<w:showingPlcHdr/>")): EditorView {
    const view = overHint(body);
    const others = emptyControls(view.state.doc).length;
    compose(view, 1, ["ㅎ"]);
    composition(view, "compositionstart");
    const { tr, selection } = view.state;
    view.dispatch(tr.delete(selection.from - 1, selection.from));
    expect(view.composing).toBe(true);
    expect(emptyControls(view.state.doc)).toHaveLength(others + 1);
    expect(view.state.storedMarks).toBeNull();
    return view;
  }

  it("writes into the control", () => {
    const view = erased();
    composition(view, "compositionend");
    caretBefore(view);
    compose(view, 2, ["ㄱ", "글"]);

    expect(controlTexts(view.state.doc)).toEqual(["글"]);
    expect(emptyControls(view.state.doc)).toHaveLength(0);
  });

  it("writes in the look the control gives its contents", () => {
    const view = erased(
      BETWEEN("<w:rPr><w:b/></w:rPr><w:showingPlcHdr/>").replace(
        run(PLACEHOLDER),
        run(PLACEHOLDER).replace("<w:r>", "<w:r><w:rPr><w:i/></w:rPr>")
      )
    );
    composition(view, "compositionend");
    caretBefore(view);
    compose(view, 2, ["ㄱ", "글"]);

    const { from } = rangeOfText(view.state.doc, "글");
    expect(
      docxSchema.marks.run.isInSet(view.state.doc.nodeAt(from)?.marks ?? [])
        ?.attrs.rPr
    ).toBe("<w:rPr><w:b/></w:rPr>");
  });

  it("leaves a caret moved in front of the control later on", () => {
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
    try {
      const view = erased();
      composition(view, "compositionend");
      vi.advanceTimersByTime(100);
      caretBefore(view);
      compose(view, 2, ["글"]);

      expect(controlTexts(view.state.doc)).toEqual([]);
    } finally {
      vi.useRealTimers();
    }
  });

  it("leaves a caret read anywhere else as the composition ends", () => {
    const caretAt = (view: EditorView, at: number) => {
      composition(view, "compositionend");
      view.dispatch(
        view.state.tr.setSelection(TextSelection.create(view.state.doc, at))
      );
      return view.state.selection.from;
    };
    // In front of another control holding nothing
    const two = `<w:p>${control("", { id: 9 })}${run("From ")}${control(run(PLACEHOLDER))}</w:p>`;
    expect(caretAt(erased(two), 1)).toBe(1);

    const written = overHint(BETWEEN());
    compose(written, 1, ["한글"]);
    const inside = written.state.selection.from - 1;
    expect(caretAt(written, inside)).toBe(inside);
  });

  it("leaves the caret of the next composition where it is read", () => {
    const view = erased();
    composition(view, "compositionend");
    composition(view, "compositionstart");
    expect(view.composing).toBe(true);
    const behind = view.state.selection.from;
    caretBefore(view);

    expect(view.state.selection.from).toBe(behind - 1);
  });

  it("writes beside the control once a press puts the caret there", () => {
    const view = erased();
    composition(view, "compositionend");
    caretBefore(view, true);
    compose(view, 2, ["ㄱ", "글"]);

    expect(controlTexts(view.state.doc)).toEqual([]);
    expect(emptyControls(view.state.doc)).toHaveLength(1);
  });

  it("leaves a caret moved in front of a control the keyboard emptied", () => {
    const view = overHint(BETWEEN());
    view.dispatch(view.state.tr.deleteSelection());
    caretBefore(view);
    compose(view, 1, ["글"]);

    expect(controlTexts(view.state.doc)).toEqual([]);
  });
});
