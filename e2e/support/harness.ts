/**
 * Opening the harness page and reading it back.
 *
 * Everything a test asserts is read through `window.docxHarness` (`../harness/api`), so a test
 * never has to know how the editor draws itself.
 */

import { expect, type Page } from "@playwright/test";
import type { EditRefusal } from "../../src/editor/editRefusal";
import { editorClassNames } from "../../src/styles/classNames";
import type {
  BlockReport,
  CaretBox,
  CompositionCounts,
  InlineControlReport,
  SelectionReport,
  ShownReport,
} from "../harness/api";

export type { BlockReport, CaretBox, CompositionCounts, InlineControlReport };

/** Presses the platform's primary application shortcut. */
export function pressModKey(page: Page, key: string): Promise<void> {
  const modifier = process.platform === "darwin" ? "Meta" : "Control";
  return page.keyboard.press(`${modifier}+${key}`);
}

/** Opens the page over one fixture, in the asked mode, and waits until the editor has drawn it */
export async function openHarness(
  page: Page,
  fixture: string,
  mode: "edit" | "comment" | "readOnly" = "edit"
): Promise<void> {
  await page.goto(`/?fixture=${fixture}&mode=${mode}`);
  await page.waitForFunction(() => Boolean(window.docxHarness));
  await expect(page.locator(`.${editorClassNames.sheet}`)).toBeVisible();
  // The page overlay finds its positions on the frames after the first paint
  await settle(page);
}

/** Waits for two animation frames, which is where a remeasure lands */
export function settle(page: Page): Promise<void> {
  return page.evaluate(
    () =>
      new Promise<void>((resolve) => {
        requestAnimationFrame(() => requestAnimationFrame(() => resolve()));
      })
  );
}

export function blocks(page: Page): Promise<BlockReport[]> {
  return page.evaluate(() => window.docxHarness.blocks());
}

export function docText(page: Page): Promise<string> {
  return page.evaluate(() => window.docxHarness.text());
}

export function composing(page: Page): Promise<boolean> {
  return page.evaluate(() => window.docxHarness.composing());
}

export function compositions(page: Page): Promise<CompositionCounts> {
  return page.evaluate(() => window.docxHarness.compositions());
}

export function pushes(page: Page): Promise<string> {
  return page.evaluate(() => window.docxHarness.pushes());
}

export function pagination(page: Page): Promise<string> {
  return page.evaluate(() => window.docxHarness.pagination());
}

export function spaces(page: Page): Promise<string> {
  return page.evaluate(() => window.docxHarness.spaces());
}

/**
 * The scale the paper is drawn at: the page layer's own transform and every transform above it,
 * which is the number a rectangle read off the screen is divided by to reach the paper
 * (`src/styles/visualScale`).
 */
export function pageScale(page: Page): Promise<number> {
  return page.evaluate((classes) => {
    const layer = document.querySelector(`.${classes.pageLayer}`);
    if (!(layer instanceof HTMLElement)) throw new Error("page layer missing");
    let scale = 1;
    for (let at: Element | null = layer; at !== null; at = at.parentElement) {
      const drawn = getComputedStyle(at).transform;
      // A matrix is what a transform resolves to, and its first number is the horizontal scale
      if (drawn && drawn !== "none") scale *= new DOMMatrixReadOnly(drawn).a;
    }
    return scale;
  }, editorClassNames);
}

/**
 * Where each grey band between two pages is drawn, top to bottom, measured on the sheet.
 *
 * The band that opens between one page and the next stands at the end of the page above it, so
 * the distance between two of them is the height of the page in between.
 */
export function pageBands(page: Page): Promise<number[]> {
  return page.$$eval(`.${editorClassNames.pageSplit}`, (bands) =>
    bands.map((band) =>
      band instanceof HTMLElement
        ? Number.parseFloat(band.style.top)
        : Number.NaN
    )
  );
}

/** The width of the paper as drawn, its margins included */
export function sheetWidth(page: Page): Promise<number> {
  return page.$eval(
    `.${editorClassNames.sheet}`,
    (sheet) => sheet.getBoundingClientRect().width
  );
}

/**
 * The height of the paper as drawn, which the editor grows to the number of pages so that the
 * last page reads as a whole sheet. The band positions are measured from its top
 */
export function sheetHeight(page: Page): Promise<number> {
  return page.$eval(
    `.${editorClassNames.sheet}`,
    (sheet) => sheet.getBoundingClientRect().height
  );
}

export function caretBox(page: Page): Promise<CaretBox> {
  return page.evaluate(() => window.docxHarness.caretBox());
}

export function selection(page: Page): Promise<SelectionReport> {
  return page.evaluate(() => window.docxHarness.selection());
}

export function shown(page: Page): Promise<ShownReport> {
  return page.evaluate(() => window.docxHarness.shown());
}

export function lockedText(page: Page): Promise<string> {
  return page.evaluate(() => window.docxHarness.lockedText());
}

/** What one note of the open document says, as the document holds it */
export function noteText(
  page: Page,
  id: string,
  kind: "footnote" | "endnote" = "footnote"
): Promise<string> {
  return page.evaluate(
    ([noteKind, noteId]) => window.docxHarness.noteText(noteKind, noteId),
    [kind, id] as const
  );
}

/** The node types the first block of one note holds, in order */
export function noteOpening(
  page: Page,
  id: string,
  kind: "footnote" | "endnote" = "footnote"
): Promise<string[]> {
  return page.evaluate(
    ([noteKind, noteId]) => window.docxHarness.noteOpening(noteKind, noteId),
    [kind, id] as const
  );
}

export function blockHeight(page: Page, blockIndex: number): Promise<number> {
  return page.evaluate(
    (index) => window.docxHarness.blockHeight(index),
    blockIndex
  );
}

export function caretAt(
  page: Page,
  blockIndex: number,
  offset: number
): Promise<number> {
  return page.evaluate(
    ([block, at]) => window.docxHarness.caretAt(block, at),
    [blockIndex, offset]
  );
}

/**
 * Selects a stretch of one block and waits until the editor holds that exact selection and the
 * focus, which is the precondition every command reading the selection is run against.
 *
 * The stretch is set through one transaction rather than through a run of Shift+ArrowRight presses.
 * An arrow key is left to the browser's own selection extension and read back into the editor state
 * asynchronously, and a busy main thread loses some of those extensions, so a run of presses leaves
 * a shorter stretch selected than it asked for and sometimes none at all. A command that reports it
 * did nothing over an empty selection - Cmd+K, where no link can go on a caret standing in none -
 * then quietly does nothing, and the test waits for a panel that was never asked to open.
 */
export async function selectText(
  page: Page,
  blockIndex: number,
  offset: number,
  length: number
): Promise<void> {
  const from = await page.evaluate(
    ([block, at, span]) => window.docxHarness.selectText(block, at, span),
    [blockIndex, offset, length]
  );
  await expect
    .poll(async () => ({
      ...(await selection(page)),
      focused: await editorFocused(page),
    }))
    .toEqual({
      from,
      to: from + length,
      anchor: from,
      head: from + length,
      focused: true,
    });
}

export function caretInCell(page: Page): Promise<string> {
  return page.evaluate(() => window.docxHarness.caretInCell());
}

export function caretInText(
  page: Page,
  needle: string,
  offset: number
): Promise<number> {
  return page.evaluate(
    ([text, at]) => window.docxHarness.caretInText(text, at),
    [needle, offset] as const
  );
}

export function refusals(page: Page): Promise<EditRefusal[]> {
  return page.evaluate(() => window.docxHarness.refusals());
}

export function rightClick(page: Page): Promise<void> {
  return page.evaluate(() => {
    window.docxHarness.rightClick();
  });
}

export function tableRows(page: Page): Promise<number> {
  return page.evaluate(() => window.docxHarness.tableRows());
}

/** Whether the paper itself holds the focus, rather than a panel or a menu drawn over it */
export function editorFocused(page: Page): Promise<boolean> {
  return page.evaluate(
    (sheet) => document.activeElement?.classList.contains(sheet) === true,
    editorClassNames.sheet
  );
}

/** What the focus is on, by its accessible name or the text written on it */
export function focused(page: Page): Promise<string> {
  return page.evaluate(() => {
    const found = document.activeElement;
    if (!(found instanceof HTMLElement)) return "";
    return found.getAttribute("aria-label") ?? found.textContent ?? "";
  });
}

export function inlineControls(page: Page): Promise<InlineControlReport[]> {
  return page.evaluate(() => window.docxHarness.inlineControls());
}

export function emptyRuns(page: Page): Promise<number> {
  return page.evaluate(() => window.docxHarness.emptyRuns());
}

export function highlightOf(
  page: Page,
  needle: string
): Promise<string | null> {
  return page.evaluate((text) => window.docxHarness.highlightOf(text), needle);
}

export function lock(
  page: Page,
  blockIndex: number,
  offset: number,
  length: number
): Promise<boolean> {
  return page.evaluate(
    ([block, at, span]) => window.docxHarness.lock(block, at, span),
    [blockIndex, offset, length]
  );
}

/** The block of a fixture the tests type into: the first paragraph carrying text */
export function firstTextParagraph(found: readonly BlockReport[]): BlockReport {
  const paragraph = found.find(
    (block) => block.type === "paragraph" && block.docText.length > 0
  );
  if (!paragraph) throw new Error("the fixture holds no paragraph with text");
  return paragraph;
}
