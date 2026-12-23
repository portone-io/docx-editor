// @vitest-environment jsdom
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import type { Node as PMNode } from "prosemirror-model";
import { TextSelection } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";
import { afterEach, describe, expect, it } from "vitest";
import {
  LETTER_SECT_PR,
  makeNotesDocx,
  NOTE_BODY,
} from "../../__testing__/docx";
import { importDocx } from "../../docx/importDocx";
import { storyOf, storyText } from "../../docx/story";
import { storyKey } from "../../schema/stories";
import { DEFAULT_FONT_FALLBACKS } from "../../styles/fontStack";
import { readContextOf } from "../clipboard/readContext";
import { undo } from "../commands/historyCommands";
import { createEditorView, editorStateForSession } from "../createEditor";
import { documentOf, storyDocument } from "../editorDocument";
import { noteExtensions, noteHost } from "../notes/noteSurface";
import {
  createStoryView,
  type StoryExtensions,
  type StoryHost,
  type StoryView,
  type SurfaceCapability,
} from "./storyView";

const FOOTNOTE = storyKey("footnote", "2");

const opened: { main: EditorView | null; story: StoryView | null } = {
  main: null,
  story: null,
};

afterEach(() => {
  opened.story?.destroy();
  opened.main?.destroy();
  opened.story = null;
  opened.main = null;
});

function mainView(bytes: Uint8Array = makeNotesDocx()): EditorView {
  const view = createEditorView({
    mount: document.createElement("div"),
    state: editorStateForSession(importDocx(bytes)),
    onStateChange: () => {},
  });
  opened.main = view;
  return view;
}

/** The footnote opened for editing, the way a row does it (`ui/notes/StoryRow`) */
function openFootnote(
  main: EditorView,
  host: StoryHost = noteHost(main, () => {}),
  extensions: StoryExtensions = noteExtensions(
    main,
    storyKey("footnote", "2"),
    () => "1"
  )
): StoryView {
  const story = createStoryView({
    mount: document.createElement("div"),
    host,
    key: FOOTNOTE,
    document: storyDocument(
      documentOf(main.state),
      documentOf(main.state).geometry
    ),
    fontFallbacks: DEFAULT_FONT_FALLBACKS,
    extensions,
  });
  opened.story = story;
  return story;
}

/** The key `Mod` stands for here, read the way the keymap reads it */
const MOD = /Mac/.test(navigator.platform) ? "metaKey" : "ctrlKey";

function pressed(
  view: EditorView,
  key: string,
  { mod = true, shift = false } = {}
): boolean {
  const event = new KeyboardEvent("keydown", {
    key,
    [MOD]: mod,
    shiftKey: shift,
    bubbles: true,
    cancelable: true,
  });
  return view.someProp("handleKeyDown", (run) => run(view, event)) === true;
}

function footnoteIn(doc: PMNode): PMNode | null {
  return storyOf(doc, FOOTNOTE);
}

/** The notes package with a bookmark around the words of the footnote's first line */
function bookmarkedNotes(): Uint8Array {
  const parts = unzipSync(makeNotesDocx());
  const words = '<w:r><w:t xml:space="preserve">Footnote body</w:t></w:r>';
  const notes = strFromU8(parts["word/footnotes.xml"]);
  parts["word/footnotes.xml"] = strToU8(
    notes.replace(
      words,
      `<w:bookmarkStart w:id="1" w:name="b"/>${words}<w:bookmarkEnd w:id="1"/>`
    )
  );
  return zipSync(parts);
}

describe("the view one story is edited in", () => {
  it("writes a keystroke into the host and nowhere else", () => {
    const main = mainView();
    const bodyBefore = main.state.doc.textContent;
    const story = openFootnote(main);

    story.view.dispatch(story.view.state.tr.insertText("!", 2));

    expect(storyText(footnoteIn(main.state.doc))).toBe(
      "!Footnote body\nSecond line"
    );
    expect(main.state.doc.textContent).toBe(bodyBefore);
    // The document holds the one history both surfaces share, so the edit is there to take back
    expect(undo(main.state)).toBe(true);
  });

  it("keeps the bookmark around words replaced in part or joined to the line below", () => {
    const main = mainView(bookmarkedNotes());
    const story = openFootnote(main);
    const markers = () =>
      footnoteIn(main.state.doc)
        ?.child(0)
        .children.map(({ type }) => type.name);
    const line = story.view.state.doc.child(0);
    const number = "rawRunContent";
    const select = (from: number, to: number) =>
      story.view.dispatch(
        story.view.state.tr.setSelection(
          TextSelection.create(story.view.state.doc, from, to)
        )
      );

    select(line.content.size - 4, line.content.size);
    story.view.dispatch(story.view.state.tr.insertText("New"));
    expect(storyText(footnoteIn(main.state.doc))).toBe(
      "Footnote New\nSecond line"
    );
    expect(markers()).toEqual([number, "rawInline", "text", "rawInline"]);

    const end = 1 + story.view.state.doc.child(0).content.size;
    select(end - 1, end - 1);
    expect(pressed(story.view, "Delete", { mod: false })).toBe(true);
    expect(storyText(footnoteIn(main.state.doc))).toBe(
      "Footnote NewSecond line"
    );
    expect(markers()).toEqual([
      number,
      "rawInline",
      "text",
      "rawInline",
      "text",
    ]);
  });

  it("takes an edit back from inside the story through the host's history", () => {
    const main = mainView();
    const story = openFootnote(main);
    story.view.dispatch(story.view.state.tr.insertText("!", 2));
    expect(storyText(footnoteIn(main.state.doc))).toContain("!");

    expect(pressed(story.view, "z")).toBe(true);
    story.sync();

    expect(storyText(footnoteIn(main.state.doc))).toBe(
      "Footnote body\nSecond line"
    );
    expect(storyText(story.view.state.doc)).toBe("Footnote body\nSecond line");
  });

  it("never undoes on the redo key, whose letter Caps Lock leaves lowercase", () => {
    const main = mainView();
    const story = openFootnote(main);
    story.view.dispatch(story.view.state.tr.insertText("!", 2));

    expect(pressed(story.view, "z", { shift: true })).toBe(true);
    expect(storyText(footnoteIn(main.state.doc))).toContain("!");
  });

  it("keeps an open composition when the main story says the same thing", () => {
    const main = mainView();
    const story = openFootnote(main);
    story.view.dispatch(story.view.state.tr.insertText("!", 2));
    const held = story.view.state;

    story.sync();

    // Nothing was replaced, so the very state the keystroke left is the one still standing and
    // whatever the browser is composing in it was never redrawn
    expect(story.view.state).toBe(held);
  });

  it("replaces the content when an undo changes the story", () => {
    const main = mainView();
    const story = openFootnote(main);
    story.view.dispatch(story.view.state.tr.insertText("!", 2));
    const typed = story.view.state.doc;

    main.dispatch(main.state.tr.setDocAttribute("stories", {}));
    main.dispatch(
      main.state.tr.setDocAttribute("stories", {
        [FOOTNOTE]: typed.type.schema.nodes.doc
          .create(null, [
            typed.type.schema.nodes.paragraph.create(
              null,
              typed.type.schema.text("Rewritten")
            ),
          ])
          .toJSON(),
      })
    );
    story.sync();

    expect(storyText(story.view.state.doc)).toBe("Rewritten");
    expect(story.view.state.doc).not.toBe(typed);
  });

  it("keeps its state when the host refuses a write", () => {
    const main = mainView();
    const refusing: StoryHost = {
      ...noteHost(main, () => {}),
      write: () => false,
    };
    const story = openFootnote(main, refusing);
    const before = story.view.state;

    story.view.dispatch(story.view.state.tr.insertText("!", 2));

    expect(story.view.state.doc).toBe(before.doc);
    expect(storyText(footnoteIn(main.state.doc))).toBe(
      "Footnote body\nSecond line"
    );
  });

  it("keeps the state an edit left when the host has nothing to write", () => {
    const main = mainView();
    const story = openFootnote(main);
    const before = story.view.state;

    // The same words over themselves: the story ends up saying what it already said, so the
    // document writes nothing, which is not the same as turning the edit down
    story.view.dispatch(story.view.state.tr.insertText("Footnote body", 2, 15));

    // The view stands on what the edit left rather than being wound back onto what it was,
    // which is what breaks an open composition
    expect(story.view.state).not.toBe(before);
    expect(story.view.state.doc).not.toBe(before.doc);
    expect(storyText(story.view.state.doc)).toBe("Footnote body\nSecond line");
  });

  it("reads a paste against the paper its snapshot names", () => {
    const main = mainView(makeNotesDocx(NOTE_BODY + LETTER_SECT_PR));
    const story = openFootnote(main);

    const context = readContextOf(story.view.state, document);

    expect(context.geometry).toBe(documentOf(story.view.state).geometry);
    expect(context.geometry).toEqual(documentOf(main.state).geometry);
    // A story has nowhere of its own to write a list definition
    expect(context.numbering.canCreate).toBe(false);
  });

  it("registers the view that holds the caret and lets go on the way out", () => {
    const main = mainView();
    const registered: (EditorView | null)[] = [];
    const story = openFootnote(
      main,
      noteHost(main, (_key, view) => registered.push(view))
    );

    story.view.dom.dispatchEvent(new FocusEvent("focus"));
    expect(registered).toEqual([story.view]);

    story.destroy();
    opened.story = null;
    expect(registered).toEqual([story.view, null]);
  });
});

describe("the keys one story is edited with", () => {
  /** A caret standing over a word, which is what the link panel would open about */
  function overAWord(story: StoryView): void {
    story.view.dispatch(
      story.view.state.tr.setSelection(
        TextSelection.create(story.view.state.doc, 2, 6)
      )
    );
  }

  it("binds an editor key only where the story takes what the key puts in", () => {
    const main = mainView();
    const linking = openFootnote(main, undefined, {
      ...noteExtensions(main, storyKey("footnote", "2"), () => "1"),
      takes: new Set<SurfaceCapability>(["link"]),
    });
    overAWord(linking);

    expect(pressed(linking.view, "k")).toBe(true);

    linking.destroy();
    opened.story = null;
    const note = openFootnote(main);
    overAWord(note);

    // A note takes no link, so the key falls through the way the button is drawn dead
    expect(pressed(note.view, "k")).toBe(false);
  });
});

describe("the state one story is edited in", () => {
  it("keeps no history of its own, since the document holds the one both share", () => {
    const main = mainView();
    const story = openFootnote(main);
    story.view.dispatch(story.view.state.tr.insertText("!", 2));

    // Taking that keystroke back is the document's to do, so the story's own state has nothing
    expect(undo(story.view.state)).toBe(false);
    expect(undo(main.state)).toBe(true);
  });
});
