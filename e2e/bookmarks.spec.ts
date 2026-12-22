/**
 * Editing text with a bookmark in it, through the gestures a reader makes.
 *
 * A bookmark's two ends draw nothing, so nobody can see that a selection takes one in. Every gesture
 * here is therefore made twice, over a document holding bookmarks and over the same document
 * without them, and both have to come out reading, formatted and divided the same, with the caret
 * in the same place. A browser settles much of this by itself - what a triple click selects, what
 * a deleted span leaves behind, where a composition starts - which is what jsdom cannot show.
 */

import { expect, type Page, test } from "@playwright/test";
import type { ShownReport } from "./harness/api";
import {
  blocks,
  caretAt,
  docText,
  openHarness,
  pressModKey,
  refusals,
  settle,
  shown,
} from "./support/harness";
import { commitComposition, compose, imeSession } from "./support/ime";

type Gesture = (page: Page) => Promise<void>;

/** One spot in a line of text, in the coordinates a pointer takes it by */
async function pointIn(
  page: Page,
  text: string,
  offset: number
): Promise<{ x: number; y: number }> {
  return page.evaluate(
    ([needle, at]) => {
      const texts = document.createTreeWalker(
        document.querySelector(".ProseMirror") ?? document.body,
        NodeFilter.SHOW_TEXT
      );
      for (let node = texts.nextNode(); node; node = texts.nextNode()) {
        const found = (node.nodeValue ?? "").indexOf(needle);
        if (found < 0) continue;
        const range = document.createRange();
        range.setStart(node, found + at);
        range.collapse(true);
        const box = range.getBoundingClientRect();
        return { x: box.x, y: box.y + box.height / 2 };
      }
      throw new Error(`text not drawn: ${needle}`);
    },
    [text, offset] as const
  );
}

function tripleClick(text: string): Gesture {
  return async (page) => {
    const at = await pointIn(page, text, 3);
    await page.mouse.click(at.x, at.y, { clickCount: 3 });
    await settle(page);
  };
}

function clickIn(text: string, offset: number): Gesture {
  return async (page) => {
    const at = await pointIn(page, text, offset);
    await page.mouse.click(at.x, at.y);
    await settle(page);
  };
}

function drag(from: [string, number], to: [string, number]): Gesture {
  return async (page) => {
    const start = await pointIn(page, ...from);
    const end = await pointIn(page, ...to);
    await page.mouse.move(start.x, start.y);
    await page.mouse.down();
    await page.mouse.move(end.x, end.y, { steps: 8 });
    await page.mouse.up();
    await settle(page);
  };
}

function press(...keys: string[]): Gesture {
  return async (page) => {
    for (const key of keys) await page.keyboard.press(key);
    await settle(page);
  };
}

const type =
  (text: string): Gesture =>
  async (page) => {
    await page.keyboard.type(text);
    await settle(page);
  };

const composeHangul: Gesture = async (page) => {
  const cdp = await imeSession(page);
  await compose(cdp, ["ㅎ", "하", "한"]);
  await commitComposition(cdp, "한");
  await compose(cdp, ["ㄱ", "그", "글"]);
  await commitComposition(cdp, "글");
  await settle(page);
};

const paste =
  (html: string, text: string): Gesture =>
  async (page) => {
    await page.evaluate(
      ([rich, plain]) => {
        const clipboardData = new DataTransfer();
        if (rich !== "") clipboardData.setData("text/html", rich);
        clipboardData.setData("text/plain", plain);
        document.querySelector(".ProseMirror")?.dispatchEvent(
          new ClipboardEvent("paste", {
            clipboardData,
            bubbles: true,
            cancelable: true,
          })
        );
      },
      [html, text] as const
    );
    await settle(page);
  };

const cut: Gesture = async (page) => {
  await pressModKey(page, "x");
  await settle(page);
};

const selectAll: Gesture = async (page) => {
  await clickIn("Opening", 3)(page);
  await pressModKey(page, "a");
  await settle(page);
};

/** The ways a line or two gets selected, over each shape a bookmark takes in the fixture */
const SELECTIONS: Readonly<Record<string, Gesture>> = {
  "a triple click on a heading an empty pair opens": tripleClick("Heading"),
  "a triple click on a clause a pair wraps": tripleClick("Clause"),
  "a drag over two paragraphs": drag(["Heading", 0], ["Clause words", 12]),
  "a drag across a pair inside a word": drag(["Split wo", 6], ["rd here", 2]),
  "a drag over a pair crossing paragraphs": drag(["opens", 2], ["closes", 3]),
  "everything selected": selectAll,
};

/** What is done to what was selected, and then to the line it leaves */
const EDITS: Readonly<Record<string, Gesture>> = {
  "typing over it": type("new"),
  "composing Hangul over it": composeHangul,
  "Delete, then typing": async (page) => {
    await press("Delete")(page);
    await type("new")(page);
  },
  "Backspace, then composing Hangul": async (page) => {
    await press("Backspace")(page);
    await composeHangul(page);
  },
  "cutting it, then typing": async (page) => {
    await cut(page);
    await type("new")(page);
  },
  "pasting a line over it": paste("", "pasted"),
  "pasting paragraphs over it": paste("<p>one</p><p>two</p>", "one\n\ntwo"),
  "Enter over it": press("Enter"),
};

/** The platform's own key for deleting a word backwards */
const WORD_BACKSPACE =
  process.platform === "darwin" ? "Alt+Backspace" : "Control+Backspace";

/** The keys that reach past a caret standing beside a marker */
const CARETS: Readonly<Record<string, Gesture>> = {
  "Backspace at the start of a heading an empty pair opens": async (page) => {
    await clickIn("Heading", 3)(page);
    await press("Home", "Backspace")(page);
  },
  "Delete at the end of the line before it": async (page) => {
    await clickIn("Opening", 3)(page);
    await press("End", "Delete")(page);
  },
  "Backspace at the start of a clause a pair wraps": async (page) => {
    await clickIn("Clause", 3)(page);
    await press("Home", "Backspace")(page);
  },
  "Backspace beside a pair inside a word": async (page) => {
    await clickIn("rd here", 1)(page);
    await press("Backspace", "Backspace")(page);
  },
  "Delete beside a pair inside a word": async (page) => {
    await clickIn("Split wo", 7)(page);
    await press("Delete", "Delete")(page);
  },
  "a word deleted backwards over a pair inside it": async (page) => {
    await clickIn("rd here", 2)(page);
    await press(WORD_BACKSPACE)(page);
  },
  "typing at the start of a heading an empty pair opens": async (page) => {
    await clickIn("Heading", 3)(page);
    await press("Home")(page);
    await type("New ")(page);
  },
  "a word deleted backwards from the start of a heading": async (page) => {
    await clickIn("Heading", 3)(page);
    await press("Home", WORD_BACKSPACE)(page);
  },
};

/** The same gesture over the document without its bookmarks */
async function without(page: Page, act: Gesture): Promise<ShownReport> {
  await openHarness(page, "bookmarks-removed");
  await act(page);
  return shown(page);
}

/** The markers of a bookmark that lost one of its ends */
function halves(markers: string[]): string[] {
  const idOf = (marker: string) => /w:id="(\d+)"/.exec(marker)?.[1];
  return markers.filter(
    (marker) => markers.filter((it) => idOf(it) === idOf(marker)).length !== 2
  );
}

async function readsAlike(page: Page, act: Gesture): Promise<void> {
  const expected = await without(page, act);
  await openHarness(page, "bookmarks");
  const before = await shown(page);
  await act(page);
  const after = await shown(page);

  expect({ ...after, markers: [] }).toEqual(expected);
  expect(halves(after.markers)).toEqual([]);
  expect(await refusals(page)).toEqual([]);

  // Everything the gesture did goes back, and comes again, the bookmarks included
  for (let step = 0; step < 6; step += 1) await pressModKey(page, "z");
  await settle(page);
  expect({ ...(await shown(page)), from: 0, to: 0 }).toEqual({
    ...before,
    from: 0,
    to: 0,
  });
  for (let step = 0; step < 6; step += 1) await pressModKey(page, "Shift+Z");
  await settle(page);
  expect((await shown(page)).paragraphs).toEqual(after.paragraphs);
  expect((await shown(page)).markers).toEqual(after.markers);
}

for (const [selecting, select] of Object.entries(SELECTIONS)) {
  test(`${selecting} is edited as it is without the bookmark`, async ({
    page,
  }) => {
    for (const [editing, edit] of Object.entries(EDITS)) {
      await test.step(editing, () =>
        readsAlike(page, async (at) => {
          await select(at);
          await edit(at);
        })
      );
    }
  });
}

for (const [name, act] of Object.entries(CARETS)) {
  test(`${name} does what it does without the bookmark`, async ({ page }) => {
    await readsAlike(page, act);
  });
}

/** Takes hold of what is selected at one spot and lets go of it at another */
function carry(from: [string, number], to: [string, number]): Gesture {
  return async (page) => {
    const start = await pointIn(page, ...from);
    const end = await pointIn(page, ...to);
    await page.mouse.move(start.x, start.y);
    await page.mouse.down();
    // macOS begins a text drag only where the press is held a moment before it moves
    await page.waitForTimeout(300);
    await page.mouse.move(end.x, end.y, { steps: 12 });
    await page.mouse.up();
    await settle(page);
  };
}

const MOVES: Readonly<Record<string, readonly [Gesture, Gesture, string]>> = {
  "the words around a pair, dragged into another line": [
    SELECTIONS["a drag across a pair inside a word"],
    carry(["Split wo", 7], ["Opening", 3]),
    "Opewordning line.",
  ],
  "words from two paragraphs, dragged into another line": [
    SELECTIONS["a drag over a pair crossing paragraphs"],
    carry(["opens", 4], ["Closing", 3]),
    "Cloensclosing line.",
  ],
};

for (const [name, [select, move, moved]] of Object.entries(MOVES)) {
  test(`${name}, lands as it does without the bookmark`, async ({ page }) => {
    await readsAlike(page, async (at) => {
      const before = await docText(at);
      await select(at);
      await move(at);
      const after = await docText(at);
      expect(after).not.toBe(before);
      expect(after.replaceAll("\n", "")).toContain(moved);
    });
  });
}

const NEW: Gesture = type("New");

/** How a marker reads in a paragraph's text */
const MARKER = "\n";

async function lines(page: Page): Promise<string[]> {
  return (await blocks(page)).map((block) => block.docText);
}

/** What was typed over goes back with one press, however many letters it was */
for (const [selecting, over] of [
  ["a heading an empty pair opens", tripleClick("Heading")],
  ["a clause a pair wraps", tripleClick("Clause")],
  ["two paragraphs", drag(["Heading", 0], ["Clause words", 12])],
] as const) {
  test(`one undo takes back what was typed over ${selecting}`, async ({
    page,
  }) => {
    await openHarness(page, "bookmarks");
    const before = await shown(page);
    await over(page);
    await NEW(page);
    await pressModKey(page, "z");
    await settle(page);

    const after = await shown(page);
    expect(after.paragraphs).toEqual(before.paragraphs);
    expect(after.markers).toEqual(before.markers);
  });
}

test("new text stands inside a bookmark whose text went in part, and alone where all of it did", async ({
  page,
}) => {
  await openHarness(page, "bookmarks");
  await drag(["Clause words", 6], ["Clause words", 12])(page);
  await NEW(page);
  expect(await lines(page)).toContain(`${MARKER}ClauseNew${MARKER}`);

  await tripleClick("ClauseNew")(page);
  await press("Delete")(page);
  await NEW(page);
  expect(await lines(page)).toContain("New");

  await tripleClick("Heading")(page);
  await press("Delete")(page);
  await NEW(page);
  expect(await lines(page)).toContain(`${MARKER}${MARKER}New`);
});

/**
 * What a caret beside a marker writes, by the line it stands in. The browser draws the spots on
 * either side of a marker as one, so only the document can say which of them the text went to.
 */
const WRITES: Readonly<Record<string, readonly [Gesture, string]>> = {
  "typed letters": [NEW, "New"],
  "composed Hangul": [composeHangul, "한글"],
};

for (const [line, holds] of [
  ["Heading words", "an empty pair opening a line"],
  ["Clause words", "a pair around a line"],
  ["Split wo", "an empty pair inside a word"],
  ["defined term", "a pair around a term"],
  ["noted words", "a pair around a commented term"],
] as const) {
  for (const [writing, [write, text]] of Object.entries(WRITES)) {
    test(`${writing} stand where the caret is beside ${holds}, once`, async ({
      page,
    }) => {
      await openHarness(page, "bookmarks");
      const drawn = await lines(page);
      const index = drawn.findIndex((it) => it.includes(line));
      const before = drawn[index];
      const beside = [...before].flatMap((it, at) =>
        it === MARKER ? [at, at + 1] : []
      );
      for (const at of new Set(beside)) {
        await openHarness(page, "bookmarks");
        await caretAt(page, index, at);
        await settle(page);
        await write(page);
        expect((await lines(page))[index]).toBe(
          before.slice(0, at) + text + before.slice(at)
        );
      }
    });
  }
}

for (const [writing, [write, text]] of Object.entries(WRITES)) {
  test(`${writing} take the place of a bookmark's first word, inside it`, async ({
    page,
  }) => {
    const first = (word: string): Gesture =>
      drag([word, 0], [word, word.length]);
    await openHarness(page, "bookmarks");
    await first("defined")(page);
    await write(page);
    expect(await lines(page)).toContain(
      `Text with a ${MARKER}${text} term${MARKER} inside`
    );

    await first("Wrapped")(page);
    await press("Delete")(page);
    await write(page);
    expect(await lines(page)).toContain(`${MARKER}${text} title${MARKER}`);
  });
}

test("a cut bookmark comes back where its text is pasted, once", async ({
  page,
}) => {
  await openHarness(page, "bookmarks");
  const before = (await shown(page)).markers;
  await drag(["Clause words", 0], ["Clause words", 12])(page);
  await cut(page);
  expect((await shown(page)).markers).toHaveLength(before.length - 2);

  await clickIn("Closing line.", 3)(page);
  for (let time = 0; time < 2; time += 1) {
    await pressModKey(page, "v");
    await settle(page);
  }
  expect((await shown(page)).markers.toSorted()).toEqual(before.toSorted());
  expect(await lines(page)).toContain(
    `Clo${MARKER}Clause words${MARKER}Clause wordssing line.`
  );
});
