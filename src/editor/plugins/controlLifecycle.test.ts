// @vitest-environment jsdom
/**
 * The two properties a control carries about outliving an edit of its contents.
 *
 * Each case edits through a state built the way the editor builds one, so the appended transaction
 * is judged by the guards exactly as it is on screen.
 */

import { unzipSync, zipSync } from "fflate";
import { baseKeymap, chainCommands } from "prosemirror-commands";
import { Fragment, type Node as PMNode, Slice } from "prosemirror-model";
import type { Command, EditorState } from "prosemirror-state";
import { describe, expect, it } from "vitest";
import { documentXmlOf, makeDocx, makeNotesDocx } from "../../__testing__/docx";
import {
  posOfText,
  rangeOfText,
  runCommand,
  select,
} from "../../__testing__/editing";
import { importDocx } from "../../docx/importDocx";
import { storyOf } from "../../docx/story";
import { W_NS } from "../../ooxml/xml";
import { docxSchema } from "../../schema";
import { storyKey } from "../../schema/stories";
import { setCellBackground } from "../../table/cellFormatting";
import {
  addColumnAfter,
  addColumnBefore,
  addRowAfter,
  addRowBefore,
} from "../../table/commands";
import { addComment } from "../commands/commentCommands";
import { toggleBold } from "../commands/formattingCommands";
import { redo, undo } from "../commands/historyCommands";
import { unlockSelection } from "../commands/lockCommands";
import { setParagraphAlign } from "../commands/paragraphCommands";
import { editorStateForSession } from "../createEditor";
import { documentOf, storyDocument } from "../editorDocument";
import { storyEditorState } from "../stories/storyState";
import { NO_CAPABILITY } from "../stories/storyView";
import { docxKeymap } from "./keymap";

const P = (text: string) =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

const R = (text: string) =>
  `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;

function sdt(content: string, props: string, id = 1): string {
  return (
    `<w:sdt><w:sdtPr><w:id w:val="${id}"/>${props}<w:richText/></w:sdtPr>` +
    `<w:sdtContent>${content}</w:sdtContent></w:sdt>`
  );
}

const TEMPORARY = "<w:temporary/>";
const PLACEHOLDER = "<w:showingPlcHdr/>";

interface Opened {
  state: EditorState;
  session: ReturnType<typeof importDocx>["session"];
}

function open(body: string): Opened {
  const opened = importDocx(makeDocx(body));
  return { state: editorStateForSession(opened), session: opened.session };
}

/** Types one character just inside the first text node reading this, and applies what follows */
function type(opened: Opened, needle: string, text: string): EditorState {
  const at = posOfText(opened.state.doc, needle);
  const placed = select(opened.state, at);
  return placed.apply(placed.tr.insertText(text, at));
}

function blockTypes(doc: PMNode): string[] {
  const names: string[] = [];
  doc.forEach((block) => {
    names.push(block.type.name);
  });
  return names;
}

function exported(state: EditorState, opened: Opened): string {
  return documentXmlOf(state.doc, opened.session);
}

describe("a control that says it goes once its contents are edited", () => {
  it("loses its wrapper on the first edit inside it, keeping the blocks it held", () => {
    const opened = open(P("Outside") + sdt(P("Inside"), TEMPORARY));

    const after = type(opened, "Inside", "!");

    expect(blockTypes(after.doc)).toEqual(["paragraph", "paragraph"]);
    expect(after.doc.textContent).toBe("OutsideI!nside");
    expect(exported(after, opened)).not.toContain("<w:sdt>");
  });

  it("stands where the edit was somewhere else", () => {
    const opened = open(P("Outside") + sdt(P("Inside"), TEMPORARY));

    const after = type(opened, "Outside", "!");

    expect(blockTypes(after.doc)).toEqual(["paragraph", "sdtBlock"]);
    expect(exported(after, opened)).toContain("<w:temporary/>");
  });

  it("takes the wrapper and the edit back together on one undo", () => {
    const opened = open(P("Outside") + sdt(P("Inside"), TEMPORARY));
    const after = type(opened, "Inside", "!");

    let back = after;
    undo(after, (tr) => {
      back = back.apply(tr);
    });

    expect(blockTypes(back.doc)).toEqual(["paragraph", "sdtBlock"]);
    expect(back.doc.textContent).toBe("OutsideInside");
  });

  it("loses the mark where the control is an inline one", () => {
    const opened = open(
      `<w:p>${R("Plain")}${sdt(R("Inside"), TEMPORARY)}</w:p>`
    );

    const after = type(opened, "Inside", "!");

    expect(exported(after, opened)).not.toContain("<w:sdt>");
    expect(after.doc.textContent).toBe("PlainI!nside");
  });

  it("stays where its lock says it may not be deleted", () => {
    const opened = open(
      P("Outside") + sdt(P("Inside"), `${TEMPORARY}<w:lock w:val="sdtLocked"/>`)
    );

    const after = type(opened, "Inside", "!");

    expect(blockTypes(after.doc)).toEqual(["paragraph", "sdtBlock"]);
  });
});

describe("a control whose contents are placeholder text", () => {
  it("drops the flag from its opening XML on the first edit inside it", () => {
    const opened = open(P("Outside") + sdt(P("Inside"), PLACEHOLDER));

    const after = type(opened, "Inside", "!");

    const control = after.doc.child(1);
    expect(control.type.name).toBe("sdtBlock");
    expect(control.attrs.sdtPrefix).not.toContain("showingPlcHdr");
    expect(control.attrs.showingPlaceholder).toBe(false);
    expect(control.textContent).toBe("I!nside");
  });

  it("keeps the placeholder text itself, which is edited like any other text", () => {
    const opened = open(P("Outside") + sdt(P("Inside"), PLACEHOLDER));

    const after = type(opened, "Inside", "!");

    const written = exported(after, opened);
    expect(written).toContain("<w:sdt>");
    expect(written).not.toContain("showingPlcHdr");
    expect(written).toContain("I!nside");
  });

  it("leaves the flag standing until something inside is edited", () => {
    const opened = open(P("Outside") + sdt(P("Inside"), PLACEHOLDER));

    const after = type(opened, "Outside", "!");

    expect(exported(after, opened)).toContain("<w:showingPlcHdr/>");
  });

  it("drops the flag from an inline control too", () => {
    const opened = open(
      `<w:p>${R("Plain")}${sdt(R("Inside"), PLACEHOLDER)}</w:p>`
    );

    const after = type(opened, "Inside", "!");

    const written = exported(after, opened);
    expect(written).toContain("<w:sdt>");
    expect(written).not.toContain("showingPlcHdr");
  });
});

/**
 * Both properties are about an edit of the control's contents, and a control holding nothing has
 * none: nothing can be typed inside it, so neither ever acts and both ride back out in the prefix.
 */
describe("a control holding nothing", () => {
  it.each([
    ["w:temporary", TEMPORARY, "<w:temporary/>"],
    ["w:showingPlcHdr", PLACEHOLDER, "<w:showingPlcHdr/>"],
  ])("keeps %s while the document is edited around it", (_name, props, xml) => {
    const opened = open(P("Outside") + sdt("", props));

    const after = type(opened, "Outside", "!");

    expect(blockTypes(after.doc)).toEqual(["paragraph", "sdtEmpty"]);
    expect(exported(after, opened)).toContain(xml);
  });

  /**
   * A step that rewrites the node where it stands covers the very stretch the walk asks about,
   * since the node holds nothing and its two ends are one and the same spot. Settling it there
   * would take away the opening XML it goes back out as, which is a file that cannot be written.
   */
  it("keeps w:temporary where a step rewrites the node where it stands", () => {
    const opened = open(P("Outside") + sdt("", TEMPORARY));
    const at = opened.state.doc.child(0).nodeSize;
    const control = opened.state.doc.child(1);

    const after = opened.state.apply(
      opened.state.tr.setNodeMarkup(at, undefined, {
        ...control.attrs,
        key: 99,
      })
    );

    expect(after.doc.child(1).attrs.sdtPrefix).toBe(control.attrs.sdtPrefix);
    expect(exported(after, opened)).toContain("<w:temporary/>");
  });
});

/**
 * The same control standing inside a paragraph (`docx/wrappers`). The typing happens in the
 * very paragraph it stands in, which is the stretch an edit of a mark's contents would be read
 * from, so this is where the two properties would act if anything could reach inside it.
 */
describe("a control a paragraph holds with nothing inside it", () => {
  it.each([
    ["w:temporary", TEMPORARY, "<w:temporary/>"],
    ["w:showingPlcHdr", PLACEHOLDER, "<w:showingPlcHdr/>"],
  ])("keeps %s while the line around it is typed in", (_name, props, xml) => {
    const opened = open(
      `<w:p>${R("Outside")}${sdt("", props)}${R("beside")}</w:p>`
    );

    const after = type(opened, "Outside", "!");
    const line = after.doc.child(0);

    expect(line.child(1).type.name).toBe("sdtEmptyInline");
    expect(
      line.child(1).attrs.temporary || line.child(1).attrs.showingPlaceholder
    ).toBe(true);
    expect(exported(after, opened)).toContain(xml);
  });
});

describe("a control a lock says may not be deleted", () => {
  it("keeps its wrapper but stops claiming to hold placeholder text", () => {
    const opened = open(
      P("Outside") +
        sdt(P("Inside"), `${PLACEHOLDER}<w:lock w:val="sdtLocked"/>`)
    );

    const after = type(opened, "Inside", "!");

    expect(blockTypes(after.doc)).toEqual(["paragraph", "sdtBlock"]);
    const written = exported(after, opened);
    expect(written).not.toContain("showingPlcHdr");
    expect(written).toContain('<w:lock w:val="sdtLocked"/>');
    expect(written).toContain("I!nside");
  });

  it("drops the flag off an inline control too", () => {
    const opened = open(
      `<w:p>${R("Plain")}${sdt(R("Inside"), `${PLACEHOLDER}<w:lock w:val="sdtLocked"/>`)}</w:p>`
    );

    const after = type(opened, "Inside", "!");

    const written = exported(after, opened);
    expect(written).toContain("<w:sdt>");
    expect(written).not.toContain("showingPlcHdr");
  });
});

describe("a control standing around a whole row", () => {
  const CELL = (text: string) => `<w:tc>${P(text)}</w:tc>`;
  const ROW = (...cells: string[]) => `<w:tr>${cells.join("")}</w:tr>`;

  const table = (firstRow: string) =>
    "<w:tbl>" +
    '<w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid>' +
    firstRow +
    ROW(CELL("Under")) +
    "</w:tbl>";

  /** The row itself stays exactly where it stood; only what the control said about it goes */
  it("lifts the wrapper off the row on the first edit in one of its cells", () => {
    const opened = open(table(sdt(ROW(CELL("Inside")), TEMPORARY)));

    const after = type(opened, "Inside", "!");
    const row = after.doc.child(0).child(0);

    expect(row.type.name).toBe("tableRow");
    expect(row.attrs.sdtPrefix).toBeNull();
    expect(row.textContent).toBe("I!nside");
    expect(exported(after, opened)).not.toContain("<w:sdt>");
  });

  it("stands where the edit was in another row", () => {
    const opened = open(table(sdt(ROW(CELL("Inside")), TEMPORARY)));

    const after = type(opened, "Under", "!");

    expect(after.doc.child(0).child(0).attrs.sdtPrefix).not.toBeNull();
    expect(exported(after, opened)).toContain("<w:temporary/>");
  });

  it("drops the placeholder flag off the row and keeps the control", () => {
    const opened = open(table(sdt(ROW(CELL("Inside")), PLACEHOLDER)));

    const after = type(opened, "Inside", "!");
    const row = after.doc.child(0).child(0);

    expect(row.attrs.sdtShowingPlaceholder).toBe(false);
    expect(row.attrs.sdtPrefix).not.toContain("showingPlcHdr");
    const written = exported(after, opened);
    expect(written).toContain("<w:sdt>");
    expect(written).not.toContain("showingPlcHdr");
  });
});

describe("several controls settling in one round", () => {
  it("lifts a group control and a plain one from the same edit", () => {
    const opened = open(
      sdt(sdt(P("Grouped"), "", 2), `${TEMPORARY}<w:group/>`) +
        sdt(P("Plain"), TEMPORARY, 3)
    );
    const grouped = posOfText(opened.state.doc, "Grouped");
    const plain = posOfText(opened.state.doc, "Plain");
    const placed = select(opened.state, grouped);

    const after = placed.apply(
      placed.tr.insertText("!", plain).insertText("!", grouped)
    );

    expect(after.doc.textContent).toBe("G!roupedP!lain");
    const written = exported(after, opened);
    expect(written).not.toContain("<w:temporary/>");
    expect(written).not.toContain("<w:group/>");
  });
});

/** A footnote's body wrapped in a control stating these props */
const NOTE_CONTROL = (props: string) =>
  sdt(`<w:p><w:r><w:footnoteRef/></w:r>${R("Footnote body")}</w:p>`, props, 9);

/** The package of `makeNotesDocx`, its footnote holding these blocks */
function notesHolding(blocks: string): Uint8Array {
  const parts = unzipSync(makeNotesDocx());
  parts["word/footnotes.xml"] = new TextEncoder().encode(
    `<w:footnotes xmlns:w="${W_NS}">` +
      '<w:footnote w:id="-1" w:type="separator">' +
      "<w:p><w:r><w:separator/></w:r></w:p></w:footnote>" +
      `<w:footnote w:id="2">${blocks}</w:footnote>` +
      "</w:footnotes>"
  );
  return zipSync(parts);
}

/** The state the footnote of that package is edited in, built as the note surface builds one */
function footnoteState(blocks: string): EditorState {
  const opening = importDocx(notesHolding(blocks));
  const main = editorStateForSession(opening);
  const story = storyOf(main.doc, storyKey("footnote", "2"));
  if (story === null) throw new Error("the document holds no footnote 2");
  const document = documentOf(main);
  return storyEditorState({
    story,
    document: storyDocument(document, document.geometry),
    protection: "none",
    keys: {},
    plugins: [],
    normalizers: [],
    takes: NO_CAPABILITY,
  });
}

describe("a control inside a side story", () => {
  it("settles in the footnote it stands in, as one in the body does", () => {
    const state = footnoteState(NOTE_CONTROL(TEMPORARY));
    const at = posOfText(state.doc, "Footnote body");
    const placed = select(state, at);

    const after = placed.apply(placed.tr.insertText("!", at));

    expect(blockTypes(after.doc)).toEqual(["paragraph"]);
    expect(after.doc.textContent).toContain("F!ootnote body");
  });

  it("drops the placeholder flag there too", () => {
    const state = footnoteState(NOTE_CONTROL(PLACEHOLDER));
    const at = posOfText(state.doc, "Footnote body");
    const placed = select(state, at);

    const after = placed.apply(placed.tr.insertText("!", at));

    const control = after.doc.child(0);
    expect(control.type.name).toBe("sdtBlock");
    expect(control.attrs.sdtPrefix).not.toContain("showingPlcHdr");
  });
});

type Edit = (state: EditorState) => EditorState;

/** Types over the stretch between two offsets of this text, or at the one offset given */
const typeAt =
  (needle: string, from: number, to = from): Edit =>
  (state) => {
    const at = rangeOfText(state.doc, needle).from;
    const placed = select(state, at + from, at + to);
    return placed.apply(placed.tr.insertText("!"));
  };

const deleteAt =
  (needle: string, from: number, to: number): Edit =>
  (state) => {
    const at = rangeOfText(state.doc, needle).from;
    return state.apply(state.tr.delete(at + from, at + to));
  };

const pasteAt =
  (needle: string, offset: number): Edit =>
  (state) => {
    const placed = select(state, rangeOfText(state.doc, needle).from + offset);
    const slice = new Slice(Fragment.from(docxSchema.text("new")), 0, 0);
    return placed.apply(
      placed.tr.replaceSelection(slice).setMeta("uiEvent", "paste")
    );
  };

const runAt =
  (command: Command, needle: string, from: number, to = from): Edit =>
  (state) => {
    const at = rangeOfText(state.doc, needle).from;
    return runCommand(select(state, at + from, at + to), command);
  };

function key(name: "Enter" | "Backspace" | "Delete"): Command {
  const bound = [docxKeymap[name], baseKeymap[name]];
  return chainCommands(...bound.filter((command) => command !== undefined));
}

/** Every edit against a control stating either property, which go and stay by the same rule */
function against<Case extends readonly unknown[]>(
  cases: readonly Case[]
): (readonly [props: string, ...Case])[] {
  return [PLACEHOLDER, TEMPORARY].flatMap((props) =>
    cases.map((each) => [props, ...each] as const)
  );
}

/** The opening XML of every inline control the document holds */
function openings(doc: PMNode): string {
  const found: string[] = [];
  doc.descendants((node) => {
    for (const mark of node.marks) {
      if (mark.type === docxSchema.marks.sdt) found.push(mark.attrs.sdtPrefix);
    }
  });
  return found.join("");
}

describe("an edit beside an inline control", () => {
  const LINE = (props: string) =>
    P("Above") +
    `<w:p>${R("Plain")}${sdt(R("Inside"), props)}${R("beyond")}</w:p>` +
    P("Below");

  const ALONE = (props: string) =>
    P("Above") + `<w:p>${sdt(R("Inside"), props)}</w:p>` + P("Below");

  it.each(
    against<[string, (props: string) => string, Edit, string]>([
      ["typing before it", LINE, typeAt("Plain", 5), "Plain!Insidebeyond"],
      ["typing after it", LINE, typeAt("Inside", 6), "PlainInside!beyond"],
      [
        "typing at the start of its line",
        ALONE,
        typeAt("Inside", 0),
        "!Inside",
      ],
      ["typing at the end of its line", ALONE, typeAt("Inside", 6), "Inside!"],
      ["pasting before it", LINE, pasteAt("Plain", 5), "PlainnewInsidebeyond"],
      ["pasting after it", LINE, pasteAt("Inside", 6), "PlainInsidenewbeyond"],
      [
        "replacing the letter before it",
        LINE,
        typeAt("Plain", 4, 5),
        "Plai!Insidebeyond",
      ],
      [
        "deleting the letter before it",
        LINE,
        deleteAt("Plain", 4, 5),
        "PlaiInsidebeyond",
      ],
      [
        "deleting the letter after it",
        LINE,
        deleteAt("beyond", 0, 1),
        "PlainInsideeyond",
      ],
      [
        "Enter before it",
        LINE,
        runAt(key("Enter"), "Plain", 5),
        "PlainInsidebeyond",
      ],
      [
        "Enter after it",
        LINE,
        runAt(key("Enter"), "Inside", 6),
        "PlainInsidebeyond",
      ],
      [
        "joining the line above onto its own",
        ALONE,
        runAt(key("Backspace"), "Inside", 0),
        "AboveInside",
      ],
      [
        "joining the line below onto its own",
        ALONE,
        runAt(key("Backspace"), "Below", 0),
        "InsideBelow",
      ],
      [
        "aligning the line it stands in",
        ALONE,
        runAt(setParagraphAlign("center"), "Inside", 2),
        "Inside",
      ],
    ])
  )("keeps %s through %s", (props, _name, body, edit, text) => {
    const opened = open(body(props));

    const after = edit(opened.state);

    expect(after.doc.eq(opened.state.doc)).toBe(false);
    expect(after.doc.textContent).toContain(text);
    expect(exported(after, opened)).toContain(props);
  });

  it.each(
    against<[string, Edit, string]>([
      [
        "deleting its first letter",
        deleteAt("Inside", 0, 1),
        "Plainnsidebeyond",
      ],
      [
        "deleting its last letter",
        deleteAt("Inside", 5, 6),
        "PlainInsidbeyond",
      ],
      ["typing over its first letter", typeAt("Inside", 0, 1), "Plain!nside"],
      ["typing over its last letter", typeAt("Inside", 5, 6), "Insid!beyond"],
      ["typing over all of it", typeAt("Inside", 0, 6), "Plain!beyond"],
      ["pasting into it", pasteAt("Inside", 3), "PlainInsnewidebeyond"],
      [
        "Enter inside it",
        runAt(key("Enter"), "Inside", 3),
        "PlainInsidebeyond",
      ],
    ])
  )("drops %s through %s", (props, _name, edit, text) => {
    const opened = open(LINE(props));

    const after = edit(opened.state);

    expect(after.doc.textContent).toContain(text);
    expect(exported(after, opened)).not.toContain(props);
  });

  it.each([PLACEHOLDER, TEMPORARY])(
    "drops %s where a selection from outside reaches into it",
    (props) => {
      const opened = open(LINE(props));
      const from = rangeOfText(opened.state.doc, "Plain").to - 2;
      const to = rangeOfText(opened.state.doc, "Inside").from + 2;
      const placed = select(opened.state, from, to);

      const after = placed.apply(placed.tr.insertText("!"));

      expect(after.doc.textContent).toContain("Pla!sidebeyond");
      expect(exported(after, opened)).not.toContain(props);
    }
  );

  it.each([PLACEHOLDER, TEMPORARY])(
    "keeps %s where only the look of its text changes",
    (props) => {
      const opened = open(LINE(props));

      const after = runAt(toggleBold, "Inside", 0, 6)(opened.state);

      const written = exported(after, opened);
      expect(written).toContain("<w:b/>");
      expect(written).toContain(props);
    }
  );

  it.each([PLACEHOLDER, TEMPORARY])(
    "keeps %s where a comment is written on it",
    (props) => {
      const opened = open(LINE(props));
      const comment = { author: "A", text: "look" };

      const after = runAt(addComment(comment), "Inside", 0, 6)(opened.state);

      expect(after.doc.eq(opened.state.doc)).toBe(false);
      expect(openings(after.doc)).toContain(props);
    }
  );

  it("drops the flag once text typed beside a control it emptied lands in it", () => {
    const opened = open(LINE(PLACEHOLDER));
    const emptied = runAt(key("Backspace"), "Inside", 0, 6)(opened.state);

    const after = emptied.apply(emptied.tr.insertText("!"));

    const written = exported(after, opened);
    expect(written).toMatch(/<w:sdtContent>.*!.*<\/w:sdtContent>/);
    expect(written).not.toContain(PLACEHOLDER);
  });

  it("takes the flag back and off again beside the letter that was deleted", () => {
    const opened = open(LINE(PLACEHOLDER));
    const after = deleteAt("Inside", 5, 6)(opened.state);

    const back = runCommand(after, undo);
    expect(back.doc.eq(opened.state.doc)).toBe(true);

    const again = runCommand(back, redo);
    expect(again.doc.eq(after.doc)).toBe(true);
    expect(runCommand(again, undo).doc.eq(opened.state.doc)).toBe(true);
  });
});

describe("two inline controls standing against each other", () => {
  const PAIR = (props: string) =>
    `<w:p>${sdt(R("First"), props, 1)}${sdt(R("Second"), props, 2)}</w:p>`;

  /** The ids of the controls still stating the property, in the order they stand */
  function stating(written: string, props: string): string[] {
    return [...written.matchAll(/<w:id w:val="(\d)"\/>(<w:\w+\/>)/g)]
      .filter(([, , stated]) => stated === props)
      .map(([, id]) => id ?? "");
  }

  it.each(
    against<[string, Edit, string[]]>([
      ["typing over the end of the first", typeAt("First", 4, 5), ["2"]],
      ["deleting the end of the first", deleteAt("First", 4, 5), ["2"]],
      ["typing over the start of the second", typeAt("Second", 0, 1), ["1"]],
      ["deleting the start of the second", deleteAt("Second", 0, 1), ["1"]],
      ["typing between the two", typeAt("First", 5), ["1", "2"]],
      ["Enter between the two", runAt(key("Enter"), "First", 5), ["1", "2"]],
    ])
  )("tells them apart by %s through %s", (props, _name, edit, left) => {
    const opened = open(PAIR(props));

    expect(stating(exported(edit(opened.state), opened), props)).toEqual(left);
  });

  it.each([PLACEHOLDER, TEMPORARY])(
    "keeps %s on the inner of two nested ones when only the outer is typed in",
    (props) => {
      const inner = sdt(R("Inner"), props, 2);
      const opened = open(
        `<w:p>${sdt(R("Outer") + inner + R("rest"), props, 1)}</w:p>`
      );

      const after = typeAt("Inner", 5)(opened.state);

      expect(after.doc.textContent).toBe("OuterInner!rest");
      expect(stating(exported(after, opened), props)).toEqual(["2"]);
    }
  );
});

describe("an edit beside a control around paragraphs", () => {
  const BLOCKS = (props: string) =>
    P("Above") + sdt(P("Inside") + P("Second"), props) + P("Below");

  it.each(
    against<[string, Edit]>([
      ["typing above it", typeAt("Above", 5)],
      ["typing below it", typeAt("Below", 0)],
      ["Enter above it", runAt(key("Enter"), "Above", 5)],
      ["Enter below it", runAt(key("Enter"), "Below", 0)],
      [
        "taking the paragraph above it away",
        (state) => state.apply(state.tr.delete(0, state.doc.child(0).nodeSize)),
      ],
    ])
  )("keeps %s through %s", (props, _name, edit) => {
    const opened = open(BLOCKS(props));

    const after = edit(opened.state);

    expect(after.doc.eq(opened.state.doc)).toBe(false);
    expect(exported(after, opened)).toContain(props);
  });

  it.each(
    against<[string, Edit]>([
      ["typing at its start", typeAt("Inside", 0)],
      ["typing at its end", typeAt("Second", 6)],
      ["Enter at its start", runAt(key("Enter"), "Inside", 0)],
      ["Enter at its end", runAt(key("Enter"), "Second", 6)],
      ["joining the paragraphs in it", runAt(key("Backspace"), "Second", 0)],
      [
        "aligning a paragraph in it",
        runAt(setParagraphAlign("center"), "Inside", 0),
      ],
      [
        "taking its first paragraph away",
        (state) => {
          const at = rangeOfText(state.doc, "Inside");
          return state.apply(state.tr.delete(at.from - 1, at.to + 1));
        },
      ],
      [
        "taking its last paragraph away",
        (state) => {
          const at = rangeOfText(state.doc, "Second");
          return state.apply(state.tr.delete(at.from - 1, at.to + 1));
        },
      ],
    ])
  )("drops %s through %s", (props, _name, edit) => {
    const opened = open(BLOCKS(props));

    expect(exported(edit(opened.state), opened)).not.toContain(props);
  });
});

it.each([PLACEHOLDER, TEMPORARY])(
  "keeps %s where the lock on the control is lifted and nothing in it changes",
  (props) => {
    const opened = open(
      sdt(P("Inside"), `${props}<w:lock w:val="contentLocked"/>`) + P("Below")
    );

    const after = runAt(unlockSelection, "Inside", 0, 6)(opened.state);

    const written = exported(after, opened);
    expect(written).not.toContain("contentLocked");
    expect(written).toContain(props);
  }
);

describe("an edit beside a wrapped cell", () => {
  const CELL = (text: string) =>
    `<w:tc><w:tcPr><w:tcW w:w="1000" w:type="dxa"/></w:tcPr>${P(text)}</w:tc>`;

  const TABLE = (props: string) =>
    '<w:tbl><w:tblPr><w:tblW w:w="2000" w:type="dxa"/></w:tblPr>' +
    '<w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid>' +
    `<w:tr>${CELL("Beside")}${sdt(CELL("Inside"), props)}</w:tr>` +
    `<w:tr>${CELL("Under")}${CELL("Corner")}</w:tr></w:tbl>`;

  it.each(
    against<[string, Edit]>([
      ["typing in the next cell", typeAt("Beside", 6)],
      ["Enter in the next cell", runAt(key("Enter"), "Beside", 6)],
      ["adding a column before it", runAt(addColumnBefore, "Inside", 0)],
      ["adding a column after it", runAt(addColumnAfter, "Inside", 0)],
      ["adding a row above it", runAt(addRowBefore, "Inside", 0)],
      ["adding a row below it", runAt(addRowAfter, "Inside", 0)],
      ["shading it", runAt(setCellBackground("#ffff00"), "Inside", 0)],
    ])
  )("keeps %s through %s", (props, _name, edit) => {
    const opened = open(TABLE(props));

    const after = edit(opened.state);

    expect(after.doc.eq(opened.state.doc)).toBe(false);
    const written = exported(after, opened);
    expect(written.split(props)).toHaveLength(2);
  });

  it.each(
    against<[string, Edit]>([
      ["typing at the start of it", typeAt("Inside", 0)],
      ["deleting its last letter", deleteAt("Inside", 5, 6)],
    ])
  )("drops %s through %s", (props, _name, edit) => {
    const opened = open(TABLE(props));

    expect(exported(edit(opened.state), opened)).not.toContain(props);
  });

  const LINES =
    `<w:tc><w:tcPr><w:tcW w:w="1000" w:type="dxa"/></w:tcPr>` +
    `${P("Inside")}${P("Second")}</w:tc>`;

  const UNDER_LINE = (row: string) =>
    P("Above") +
    '<w:tbl><w:tblPr><w:tblW w:w="2000" w:type="dxa"/></w:tblPr>' +
    '<w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid>' +
    `${row}</w:tbl>${P("Below")}`;

  const WRAPPED_CELL = (props: string) =>
    UNDER_LINE(`<w:tr>${sdt(LINES, props)}${CELL("Right")}</w:tr>`);

  const WRAPPED_ROW = (props: string) =>
    UNDER_LINE(sdt(`<w:tr>${CELL("Inside")}${CELL("Right")}</w:tr>`, props));

  /** From the middle of the line above the table to the middle of "Inside" */
  const fromAbove =
    (edit: Edit): Edit =>
    (state) =>
      edit(
        select(
          state,
          rangeOfText(state.doc, "Above").from + 2,
          rangeOfText(state.doc, "Inside").from + 2
        )
      );

  const erase: Edit = (state) => runCommand(state, key("Backspace"));
  const typeOver: Edit = (state) => state.apply(state.tr.insertText("!"));

  it.each(
    against<[string, (props: string) => string, Edit, string]>([
      ["a deletion into the cell", WRAPPED_CELL, erase, "Abside"],
      [
        "typing over a stretch into the cell",
        WRAPPED_CELL,
        typeOver,
        "Ab!side",
      ],
      ["a deletion into the row", WRAPPED_ROW, erase, "Abside"],
      ["typing over a stretch into the row", WRAPPED_ROW, typeOver, "Ab!side"],
    ])
  )(
    "drops %s through %s from above the table",
    (props, _name, body, edit, text) => {
      const opened = open(body(props));

      const after = fromAbove(edit)(opened.state);

      expect(after.doc.textContent).toContain(text);
      expect(exported(after, opened)).not.toContain(props);
    }
  );
});

describe("an edit beside a control in a footnote", () => {
  it.each([PLACEHOLDER, TEMPORARY])(
    "keeps %s until the control itself is typed in",
    (props) => {
      const state = footnoteState(
        `<w:p><w:r><w:footnoteRef/></w:r>${R("Ahead")}${sdt(R("Inside"), props)}</w:p>`
      );
      const beside = typeAt("Ahead", 5)(typeAt("Inside", 6)(state));
      expect(beside.doc.textContent).toContain("Ahead!Inside!");
      expect(openings(beside.doc)).toContain(props);

      const inside = typeAt("Inside", 5, 6)(beside);
      expect(inside.doc.textContent).toContain("Ahead!Insid!!");
      expect(openings(inside.doc)).not.toContain(props);
    }
  );
});
