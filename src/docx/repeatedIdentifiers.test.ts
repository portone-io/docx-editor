// @vitest-environment jsdom
import { unzipSync, zipSync } from "fflate";
import type { Node as PMNode } from "prosemirror-model";
import { TextSelection } from "prosemirror-state";
import { describe, expect, it } from "vitest";
import {
  bytesEqual,
  decode,
  documentXmlOf,
  makeDeclaredDocx,
  makeDocx,
  makeHeadersFootersDocx,
  makeNotesDocx,
} from "../__testing__/docx";
import { rangeOfText, runCommand } from "../__testing__/editing";
import { addComment } from "../editor/commands/commentCommands";
import {
  createEditorState,
  editorStateForSession,
} from "../editor/createEditor";
import { storyKey, storyNodeOf } from "../schema/stories";
import { onlyCommentsChangedBy } from "./commentOnlyChange";
import { exportDocx } from "./exportDocx";
import { importDocx } from "./importDocx";
import { setStory } from "./story";

const W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';

const paragraph = (text: string, id: string) =>
  `<w:p w14:paraId="${id}" w14:textId="77777777"><w:r>` +
  `<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

const REPEATED = "1EADBEEF";

const cell = (...blocks: string[]) => `<w:tc>${blocks.join("")}</w:tc>`;

const table = (...cells: string[]) =>
  `<w:tbl><w:tblGrid>${'<w:gridCol w:w="1000"/>'.repeat(cells.length)}</w:tblGrid>` +
  `<w:tr>${cells.join("")}</w:tr></w:tbl>`;

const blockControl = (...blocks: string[]) =>
  '<w:sdt><w:sdtPr><w:id w:val="7"/></w:sdtPr>' +
  `<w:sdtContent>${blocks.join("")}</w:sdtContent></w:sdt>`;

const TAIL = paragraph("tail", "00000099");

const TWICE = paragraph("one", REPEATED) + paragraph("two", REPEATED);

/** Every place a body can hold one identifier twice, each with the texts of its paragraphs */
const BODIES: readonly [where: string, body: string][] = [
  ["in body text", TWICE + TAIL],
  [
    "in two cells of one table",
    table(cell(paragraph("one", REPEATED)), cell(paragraph("two", REPEATED))) +
      TAIL,
  ],
  ["in one block content control", blockControl(TWICE) + TAIL],
  [
    "in body text and a table",
    paragraph("one", REPEATED) + table(cell(paragraph("two", REPEATED))) + TAIL,
  ],
  [
    "in a table inside a block content control and in body text",
    blockControl(table(cell(paragraph("one", REPEATED)))) +
      paragraph("two", REPEATED) +
      TAIL,
  ],
];

function expectSameParts(original: Uint8Array, exported: Uint8Array): void {
  const before = unzipSync(original);
  const after = unzipSync(exported);
  expect(Object.keys(after)).toEqual(Object.keys(before));
  for (const [path, bytes] of Object.entries(before)) {
    expect(decode(after[path])).toBe(decode(bytes));
    expect(bytesEqual(after[path], bytes)).toBe(true);
  }
}

function withPart(
  bytes: Uint8Array,
  path: string,
  root: string,
  content: string
): Uint8Array {
  const parts = unzipSync(bytes);
  parts[path] = new TextEncoder().encode(
    `<w:${root} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ${W14}>` +
      `${content}</w:${root}>`
  );
  return zipSync(parts);
}

/** The identifier the paragraph reading this goes out under, and null where it goes out without one */
function idOf(xml: string, text: string): string | null {
  const upTo = xml.slice(0, xml.indexOf(`>${text}<`));
  const tag = upTo.slice(upTo.lastIndexOf("<w:p")).replace(/^<w:pPr.*/, "");
  return tag.match(/^<w:p [^>]*w14:paraId="([^"]+)"/)?.[1] ?? null;
}

/** The file as it comes back from somebody who commented on this text and did nothing else */
function withCommentOn(bytes: Uint8Array, text: string): Uint8Array {
  const opened = importDocx(bytes);
  const state = editorStateForSession(opened);
  const { from, to } = rangeOfText(state.doc, text);
  const selected = state.apply(
    state.tr.setSelection(TextSelection.create(state.doc, from, to))
  );
  const commented = runCommand(
    selected,
    addComment({ text: "note", author: "Someone", authorId: "me" })
  );
  return exportDocx(commented.doc, opened.session);
}

describe("a file whose paragraph ids already repeat", () => {
  it.each(BODIES)("goes back out byte for byte: %s", (_, body) => {
    const bytes = makeDeclaredDocx(body);
    const { doc, session } = importDocx(bytes);

    expectSameParts(bytes, exportDocx(createEditorState(doc).doc, session));
  });

  it.each(
    BODIES.flatMap(([where, body]) =>
      ["one", "two", "tail"].map((text) => [where, text, body] as const)
    )
  )("%s: a comment on %s changes nothing but comments", (_, text, body) => {
    const bytes = makeDeclaredDocx(body);
    const exported = withCommentOn(bytes, text);

    expect(onlyCommentsChangedBy(bytes, exported, "me")).toEqual({ ok: true });
  });

  it.each(BODIES)(
    "keeps every other block as it arrived when one is edited: %s",
    (_, body) => {
      const { doc, session } = importDocx(makeDeclaredDocx(body));
      const { to } = rangeOfText(doc, "tail");
      const state = createEditorState(doc);
      const xml = documentXmlOf(
        state.apply(state.tr.insertText(" typed", to)).doc,
        session
      );

      expect(xml).toContain("typed");
      expect(xml).toContain(body.slice(0, -TAIL.length));
    }
  );

  it("keeps the id on a repeating paragraph that was typed in", () => {
    const { doc, session } = importDocx(
      makeDocx(paragraph("one", REPEATED) + paragraph("two", REPEATED))
    );
    const state = createEditorState(doc);
    const xml = documentXmlOf(
      state.apply(state.tr.insertText("!", rangeOfText(doc, "two").to)).doc,
      session
    );

    expect(idOf(xml, "one")).toBe(REPEATED);
    expect(idOf(xml, "two!")).toBe(REPEATED);
  });

  it.each([
    ["a header", makeHeadersFootersDocx(), "word/header1.xml", "hdr", TWICE],
    ["a footer", makeHeadersFootersDocx(), "word/footer1.xml", "ftr", TWICE],
    [
      "the footnotes",
      makeNotesDocx(TAIL),
      "word/footnotes.xml",
      "footnotes",
      `<w:footnote w:id="1">${TWICE}</w:footnote>`,
    ],
  ])(
    "a comment in the body beside %s repeating them changes nothing but comments",
    (_, base, path, root, content) => {
      const parts = unzipSync(withPart(base, path, root, content));
      parts["[Content_Types].xml"] ??= unzipSync(makeDeclaredDocx(TAIL))[
        "[Content_Types].xml"
      ];
      const bytes = zipSync(parts);
      const { doc, session } = importDocx(bytes);

      expectSameParts(bytes, exportDocx(doc, session));
      expect(
        onlyCommentsChangedBy(
          bytes,
          withCommentOn(bytes, path === "word/footnotes.xml" ? "tail" : "Body"),
          "me"
        )
      ).toEqual({ ok: true });
    }
  );

  it("keeps the paragraphs of an edited header the edit did not reach", () => {
    const { doc, session } = importDocx(
      withPart(
        makeHeadersFootersDocx(),
        "word/header1.xml",
        "hdr",
        TWICE + TAIL
      )
    );
    const xml = decode(
      unzipSync(
        exportDocx(
          typedInStory(doc, storyKey("header", "word/header1.xml"), "tail"),
          session
        )
      )["word/header1.xml"]
    );

    expect(xml).toContain("tail typed");
    expect(xml).toContain(TWICE);
  });

  it("keeps the footnotes an edit to another footnote did not reach", () => {
    const note = (id: string, content: string) =>
      `<w:footnote w:id="${id}">${content}</w:footnote>`;
    const untouched =
      note("1", paragraph("one", REPEATED)) +
      note("2", paragraph("two", REPEATED));
    const reference = (id: string) =>
      `<w:p><w:r><w:footnoteReference w:id="${id}"/></w:r></w:p>`;
    const { doc, session } = importDocx(
      withPart(
        makeNotesDocx(["1", "2", "3"].map(reference).join("")),
        "word/footnotes.xml",
        "footnotes",
        untouched + note("3", paragraph("three", REPEATED))
      )
    );
    const xml = decode(
      unzipSync(
        exportDocx(
          typedInStory(doc, storyKey("footnote", "3"), "three"),
          session
        )
      )["word/footnotes.xml"]
    );

    expect(xml).toContain(untouched);
    expect(idOf(xml, "three typed")).toBe(REPEATED);
  });
});

/** The document with " typed" written after the paragraph of this story reading this */
function typedInStory(
  doc: PMNode,
  key: ReturnType<typeof storyKey>,
  text: string
): PMNode {
  const story = storyNodeOf(doc, key);
  if (story === null) throw new Error(`no story: ${key}`);
  const inside = createEditorState(story);
  const typed = inside.apply(
    inside.tr.insertText(" typed", rangeOfText(story, text).to)
  );
  return setStory(createEditorState(doc).tr, key, typed.doc).doc;
}

describe("an id only one paragraph of the body arrived holding", () => {
  const body = paragraph("one", REPEATED) + TAIL;

  it.each([
    ["", makeDocx(body)],
    [
      ", although a footnote holds it too",
      withPart(
        makeNotesDocx(body),
        "word/footnotes.xml",
        "footnotes",
        `<w:footnote w:id="1">${paragraph("note", REPEATED)}</w:footnote>`
      ),
    ],
  ])("is given up by a pasted copy of the paragraph%s", (_, bytes) => {
    const { doc, session } = importDocx(bytes);
    const state = createEditorState(doc);
    const original = doc.child(0);
    const copy = original.type.create(
      { ...original.attrs, srcId: null },
      original.content
    );
    const xml = documentXmlOf(
      state.apply(state.tr.insert(doc.content.size, copy)).doc,
      session
    );

    expect(xml).toContain(body);
    expect(xml.match(/>one</g)).toHaveLength(2);
    expect(xml.match(/1EADBEEF/g)).toHaveLength(1);
  });
});

describe("a file whose content controls already repeat an id", () => {
  const around = (content: string) =>
    '<w:sdt><w:sdtPr><w:tag w:val="field"/><w:id w:val="7"/></w:sdtPr>' +
    `<w:sdtContent>${content}</w:sdtContent></w:sdt>`;
  const plain = (text: string) =>
    `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  const rows = (...content: string[]) =>
    '<w:tbl><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid>' +
    `${content.join("")}</w:tbl>`;
  const row = (text: string) => `<w:tr>${cell(plain(text))}</w:tr>`;
  const END = plain("tail");

  const REPEATING: readonly [where: string, body: string][] = [
    ["around blocks", around(plain("one")) + around(plain("two")) + END],
    [
      "around runs",
      `<w:p>${around("<w:r><w:t>one</w:t></w:r>")}</w:p>` +
        `<w:p>${around("<w:r><w:t>two</w:t></w:r>")}</w:p>${END}`,
    ],
    ["holding nothing", around("") + around("") + END],
    [
      "around cells",
      table(around(cell(plain("one"))), around(cell(plain("two")))) + END,
    ],
    ["around rows", rows(around(row("one")), around(row("two"))) + END],
    [
      "around a cell and around blocks after it",
      table(around(cell(plain("one")))) + around(plain("two")) + END,
    ],
  ];

  it.each(REPEATING)("goes back out byte for byte: %s", (_, body) => {
    const bytes = makeDeclaredDocx(body);
    const { doc, session } = importDocx(bytes);

    expectSameParts(bytes, exportDocx(createEditorState(doc).doc, session));
  });

  it.each(REPEATING)(
    "%s: a comment changes nothing but comments",
    (_, body) => {
      const bytes = makeDeclaredDocx(body);

      for (const text of ["one", "two", "tail"].filter((t) =>
        body.includes(t)
      )) {
        expect(
          onlyCommentsChangedBy(bytes, withCommentOn(bytes, text), "me")
        ).toEqual({ ok: true });
      }
    }
  );
});
