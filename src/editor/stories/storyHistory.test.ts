// @vitest-environment jsdom
import { Plugin, TextSelection, type Transaction } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";
import { afterEach, describe, expect, it } from "vitest";
import { makeNotesDocx, NOTE_BODY } from "../../__testing__/docx";
import { importDocx } from "../../docx/importDocx";
import { storyOf, storyText } from "../../docx/story";
import { type StoryKey, storyKey } from "../../schema/stories";
import { DEFAULT_FONT_FALLBACKS } from "../../styles/fontStack";
import { toggleBold } from "../commands/formattingCommands";
import { redo, undo } from "../commands/historyCommands";
import { createEditorView, editorStateForSession } from "../createEditor";
import { documentOf, storyDocument } from "../editorDocument";
import { noteExtensions, noteHost } from "../notes/noteSurface";
import { createStoryView, type StoryHost, type StoryView } from "./storyView";

const FOOTNOTE = storyKey("footnote", "2");
const ENDNOTE = storyKey("endnote", "3");
const START = Date.UTC(2026, 0, 1);

const open: (() => void)[] = [];

afterEach(() => {
  for (const close of open.splice(0)) close();
});

function bodyView(
  body = NOTE_BODY,
  consumerPlugins: readonly Plugin[] = []
): EditorView {
  const view = createEditorView({
    mount: document.createElement("div"),
    state: editorStateForSession(importDocx(makeNotesDocx(body)), {
      consumerPlugins,
    }),
    onStateChange: () => {},
  });
  open.push(() => view.destroy());
  return view;
}

function noteView(
  main: EditorView,
  key: StoryKey = FOOTNOTE,
  host: StoryHost = noteHost(main, () => {})
): StoryView {
  const held = documentOf(main.state);
  const story = createStoryView({
    mount: document.createElement("div"),
    host,
    key,
    document: storyDocument(held, held.geometry),
    fontFallbacks: DEFAULT_FONT_FALLBACKS,
    extensions: noteExtensions(main, key, () => "1"),
  });
  open.unshift(() => story.destroy());
  return story;
}

/** One surface under a clock of its own, `at` milliseconds after the test began */
function hand(view: EditorView) {
  let at = 0;
  const send = (tr: Transaction) => view.dispatch(tr.setTime(START + at));
  return {
    view,
    wait(ms: number) {
      at += ms;
    },
    caret(pos: number) {
      send(
        view.state.tr.setSelection(TextSelection.create(view.state.doc, pos))
      );
    },
    type(text: string) {
      for (const letter of text) {
        at += 50;
        send(view.state.tr.insertText(letter));
      }
    },
    erase(count: number) {
      for (let left = count; left > 0; left -= 1) {
        at += 50;
        const { from } = view.state.selection;
        send(view.state.tr.delete(from - 1, from));
      }
    },
    /** One composition, each value replacing the one before it */
    compose(id: number, values: readonly string[]) {
      const { from } = view.state.selection;
      let to = from;
      for (const value of values) {
        at += 400;
        send(
          view.state.tr.insertText(value, from, to).setMeta("composition", id)
        );
        to = from + value.length;
      }
    },
    enter() {
      at += 50;
      send(view.state.tr.split(view.state.selection.from));
    },
    bold() {
      toggleBold(view.state, send);
    },
    paste(text: string) {
      at += 50;
      const { schema } = view.state;
      send(view.state.tr.replaceSelectionWith(schema.text(text)));
    },
  };
}

type Hand = ReturnType<typeof hand>;

const footnoteText = (view: EditorView) =>
  storyText(storyOf(view.state.doc, FOOTNOTE));

const undoIn = (view: EditorView) =>
  undo(view.state, (tr) => view.dispatch(tr));
const redoIn = (view: EditorView) =>
  redo(view.state, (tr) => view.dispatch(tr));

/** What every undo leaves, one after another */
function undone(main: EditorView, read: () => string): string[] {
  const left: string[] = [];
  while (undoIn(main)) left.push(read());
  return left;
}

const GESTURES: readonly {
  readonly name: string;
  readonly steps: number;
  readonly run: (hand: Hand) => void;
}[] = [
  { name: "a word", steps: 1, run: (at) => at.type("word") },
  {
    name: "a word after a pause",
    steps: 2,
    run: (at) => {
      at.type("one");
      at.wait(600);
      at.type("two");
    },
  },
  {
    name: "letters around a move of the caret",
    steps: 2,
    run: (at) => {
      at.type("one");
      at.caret(at.view.state.selection.from - 6);
      at.type("two");
    },
  },
  {
    name: "a composed word",
    steps: 1,
    run: (at) => {
      at.compose(1, ["ㅎ", "하", "한"]);
      at.compose(2, ["ㄱ", "그", "글"]);
    },
  },
  {
    name: "composed words around a pause",
    steps: 2,
    run: (at) => {
      at.compose(1, ["ㅎ", "하", "한"]);
      at.wait(600);
      at.compose(2, ["ㄱ", "그", "글"]);
    },
  },
  { name: "a deletion key held down", steps: 1, run: (at) => at.erase(4) },
  {
    name: "a word and its last letters erased",
    steps: 1,
    run: (at) => {
      at.type("word");
      at.erase(2);
    },
  },
  {
    name: "Enter between two words",
    steps: 1,
    run: (at) => {
      at.type("one");
      at.enter();
      at.type("two");
    },
  },
  {
    name: "a format switched on between two words",
    steps: 1,
    run: (at) => {
      at.type("one");
      at.bold();
      at.type("two");
    },
  },
  {
    name: "a paste after a pause",
    steps: 2,
    run: (at) => {
      at.type("one");
      at.wait(600);
      at.paste("pasted");
    },
  },
];

describe("what one undo takes back in a note", () => {
  // The number the note opens with stands before its text, and nothing before the body's
  const inBody =
    '<w:p><w:r><w:t xml:space="preserve">Footnote body</w:t></w:r></w:p>';

  for (const { name, steps, run } of GESTURES) {
    it(`is what it takes back in the body for ${name}`, () => {
      const main = bodyView(NOTE_BODY + inBody);
      const start = main.state.doc.content.size - 1;
      const body = hand(main);
      body.caret(start);
      run(body);
      const inTheBody = undone(
        main,
        () => main.state.doc.lastChild?.textContent ?? ""
      ).length;

      const other = bodyView();
      const story = noteView(other);
      const note = hand(story.view);
      note.caret(15);
      run(note);
      const left = undone(other, () => footnoteText(other));

      expect(left).toHaveLength(steps);
      expect(inTheBody).toBe(steps);
      expect(left.at(-1)).toBe("Footnote body\nSecond line");
    });
  }

  it("never reaches a letter typed in the body in between", () => {
    const main = bodyView();
    const body = hand(main);
    const note = hand(noteView(main).view);
    note.caret(15);
    // Just after the reference, where leaving a note puts the caret
    body.caret(6);

    note.type("ab");
    body.wait(100);
    body.type("X");
    note.wait(50);
    note.type("cd");

    const read = () => `${main.state.doc.textContent}|${footnoteText(main)}`;
    expect(undone(main, read)).toEqual([
      "TextX and more|Footnote bodyab\nSecond line",
      "Text and more|Footnote bodyab\nSecond line",
      "Text and more|Footnote body\nSecond line",
    ]);
  });

  it("never reaches a letter typed in the body around it", () => {
    const main = bodyView();
    const body = hand(main);
    const note = hand(noteView(main).view);
    body.caret(6);

    body.type("X");
    note.wait(60);
    note.type("a");
    body.wait(50);
    body.type("Y");

    const read = () => main.state.doc.textContent;
    expect(undone(main, read)).toEqual([
      "TextX and more",
      "TextX and more",
      "Text and more",
    ]);
  });

  it("leaves a word typed in the body after it one step", () => {
    const main = bodyView();
    const body = hand(main);
    body.caret(8);
    hand(noteView(main).view).type("ab");
    // Behind the clock of the note's own edit, so no pause parts them
    body.type("word");

    const read = () => `${main.state.doc.textContent}|${footnoteText(main)}`;
    expect(undone(main, read)).toEqual([
      "Text and more|Footnote body\nSecond lineab",
      "Text and more|Footnote body\nSecond line",
    ]);
  });

  it("never reaches a letter typed beside the reference after it", () => {
    const main = bodyView();
    const body = hand(main);
    hand(noteView(main).view).type("ab");
    body.caret(6);
    body.type("X");

    expect(undone(main, () => footnoteText(main))).toEqual([
      "Footnote body\nSecond lineab",
      "Footnote body\nSecond line",
    ]);
  });

  for (const at of [6, 8]) {
    it(`never reaches a body edit applied without a dispatch at ${at}`, () => {
      const main = bodyView();
      const note = hand(noteView(main).view);
      note.type("ab");
      main.updateState(main.state.apply(main.state.tr.insertText("X", at)));
      note.type("cd");

      undoIn(main);
      expect(main.state.doc.textContent).toContain("X");
      expect(footnoteText(main)).toBe("Footnote body\nSecond lineab");
    });
  }

  it("goes on past a body edit kept out of the history", () => {
    const main = bodyView();
    const note = hand(noteView(main).view);
    const collaborate = (at: number) =>
      main.dispatch(
        main.state.tr.insertText("X", at).setMeta("addToHistory", false)
      );
    note.type("ab");
    collaborate(8);
    note.type("cd");
    collaborate(6);
    note.type("ef");

    expect(undone(main, () => footnoteText(main))).toEqual([
      "Footnote body\nSecond line",
    ]);
    expect(main.state.doc.textContent.match(/X/g)).toHaveLength(2);
  });

  it("holds what an application's plugin appends to each edit", () => {
    const counting = new Plugin({
      appendTransaction: (edits, _before, { tr }) =>
        edits.some((edit) => edit.docChanged && !edit.getMeta("counted"))
          ? tr.insertText(".", 1).setMeta("counted", true)
          : null,
    });
    const main = bodyView(NOTE_BODY, [counting]);
    hand(noteView(main).view).type("ab");
    expect(main.state.doc.textContent).toBe("..Text and more");

    undoIn(main);
    expect(footnoteText(main)).toBe("Footnote body\nSecond line");
  });

  it("never reaches another note", () => {
    const main = bodyView();
    const footnote = hand(noteView(main).view);
    const endnote = hand(noteView(main, ENDNOTE).view);
    footnote.type("ab");
    endnote.wait(110);
    endnote.type("cd");
    footnote.wait(110);
    footnote.type("ef");

    expect(undone(main, () => footnoteText(main))).toHaveLength(3);
  });

  it("starts again once the note was opened again", () => {
    const main = bodyView();
    const first = noteView(main);
    hand(first.view).type("ab");
    const again = hand(noteView(main).view);
    again.wait(110);
    again.type("cd");

    expect(undone(main, () => footnoteText(main))).toHaveLength(2);
  });

  it("goes on after an edit that leaves the note as it was", () => {
    const main = bodyView();
    const { view } = noteView(main);
    const note = hand(view);
    view.dispatch(view.state.tr.insertText("Footnote body", 2, 15));
    note.type("ab");

    expect(undone(main, () => footnoteText(main))).toHaveLength(1);
  });

  it("goes on after a refusal", () => {
    const main = bodyView();
    const host = noteHost(main, () => {});
    let shut = false;
    const note = hand(
      noteView(main, FOOTNOTE, {
        ...host,
        write: (...edit) => !shut && host.write(...edit),
      }).view
    );
    note.type("ab");
    shut = true;
    note.type("no");
    shut = false;
    note.type("cd");

    expect(footnoteText(main)).toBe("Footnote body\nSecond lineabcd");
    expect(undone(main, () => footnoteText(main))).toHaveLength(2);
  });

  it("keeps the note's own deletion apart from the letters erased before it", () => {
    const main = bodyView();
    const { view } = noteView(main);
    const { doc } = view.state;
    view.dispatch(
      view.state.tr.setSelection(
        TextSelection.create(doc, 2, doc.content.size - 1)
      )
    );
    view.dispatch(view.state.tr.deleteSelection());
    const event = new KeyboardEvent("keydown", { key: "Backspace" });
    view.someProp("handleKeyDown", (run) => run(view, event));

    expect(storyOf(main.state.doc, FOOTNOTE)).toBeNull();
    undoIn(main);
    expect(footnoteText(main)).toBe("");
    undoIn(main);
    expect(footnoteText(main)).toBe("Footnote body\nSecond line");
  });

  it("starts again after an undo", () => {
    const main = bodyView();
    const story = noteView(main);
    const note = hand(story.view);
    note.type("ab");
    note.wait(600);
    note.type("cd");
    undoIn(main);
    story.sync();
    note.type("ef");

    expect(undone(main, () => footnoteText(main))).toHaveLength(2);
  });

  it("puts the caret where the edit was, in a note saying what the document says", () => {
    const main = bodyView();
    const story = noteView(main);
    const note = hand(story.view);
    const back = (command: typeof undoIn, at: number) => {
      command(main);
      story.sync();
      expect(storyText(story.view.state.doc)).toBe(footnoteText(main));
      expect(story.view.state.selection.from).toBe(at);
    };
    note.caret(6);
    note.type("on");
    note.enter();
    note.type("two");

    back(undoIn, 6);
    back(redoIn, 13);
    note.caret(3);
    back(undoIn, 6);
    note.caret(16);
    back(redoIn, 13);
  });

  it("leaves the caret alone when only the protection changed", () => {
    const main = bodyView();
    let shut = false;
    const story = noteView(main, FOOTNOTE, {
      ...noteHost(main, () => {}),
      shut: () => shut,
    });
    const note = hand(story.view);
    note.type("ab");
    note.caret(4);
    shut = true;
    story.sync();

    expect(story.view.editable).toBe(false);
    expect(story.view.state.selection.from).toBe(4);
  });
});
