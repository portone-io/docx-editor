/**
 * Tab in the last cell of a table: where the focus and the caret end up, and what typing next
 * lands in, which only a browser moving its own focus can answer.
 */

import { expect, type Locator, type Page, test } from "@playwright/test";
import { editorAttributes, editorClassNames } from "../src/styles/classNames";
import {
  caretBox,
  caretInText,
  editorFocused,
  openHarness,
  pressModKey,
  refusals,
  settle,
} from "./support/harness";

/** The outermost table on the paper that opens with this cell */
function tableOf(page: Page, firstCell: string): Locator {
  return page
    .locator(`.${editorClassNames.sheet} table`)
    .filter({ hasText: firstCell })
    .first();
}

/** The text of each cell, row by row */
function cellTexts(table: Locator): Promise<string[][]> {
  return table.evaluate((element) => {
    if (!(element instanceof HTMLTableElement)) throw new Error("not a table");
    return Array.from(element.rows, (row) =>
      Array.from(row.cells, (cell) => (cell.textContent ?? "").trim())
    );
  });
}

/** The row and the cell the browser's own caret stands in */
function caretCell(page: Page): Promise<[number, number] | null> {
  return page.evaluate(() => {
    const at = window.getSelection()?.focusNode ?? null;
    const cell = (at instanceof Element ? at : at?.parentElement)?.closest(
      "td"
    );
    const row = cell?.closest("tr");
    return cell && row ? [row.rowIndex, cell.cellIndex] : null;
  });
}

test.beforeEach(async ({ page }) => {
  await openHarness(page, "table-tab");
});

test("a row is added and what is typed next goes into its first cell", async ({
  page,
}) => {
  const table = tableOf(page, "Plain first");
  await caretInText(page, "Plain last", 5);
  await page.keyboard.press("Tab");

  expect(await editorFocused(page)).toBe(true);
  expect(await caretCell(page)).toEqual([2, 0]);
  await page.keyboard.type("typed");
  expect(await cellTexts(table)).toEqual([
    ["Plain first", "Plain second"],
    ["Plain third", "Plain last"],
    ["typed", ""],
  ]);
});

test("one undo takes the row away and leaves the caret and earlier typing where they were", async ({
  page,
}) => {
  const table = tableOf(page, "Plain first");
  await caretInText(page, "Plain last", 5);
  await page.keyboard.type("X");
  await page.keyboard.press("Tab");
  await pressModKey(page, "z");

  expect(await cellTexts(table)).toEqual([
    ["Plain first", "Plain second"],
    ["Plain third", "PlainX last"],
  ]);
  await page.keyboard.type("Y");
  expect((await cellTexts(table))[1]).toEqual(["Plain third", "PlainXY last"]);
});

test("a row added below the window is scrolled into view", async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 400 });
  await settle(page);
  await caretInText(page, "Plain last", 5);
  for (let added = 0; added < 20; added += 1) {
    await page.keyboard.press("Tab");
    await page.keyboard.press("Tab");
  }
  await settle(page);

  expect(await caretCell(page)).toEqual([21, 1]);
  const caret = await caretBox(page);
  expect(caret.top).toBeGreaterThanOrEqual(0);
  expect(caret.bottom).toBeLessThanOrEqual(400);
});

test("a list paragraph in the last cell keeps its level", async ({ page }) => {
  const table = tableOf(page, "List first");
  const marker = table.locator("p").nth(1);
  const markup = () => marker.evaluate((element) => element.outerHTML);
  await caretInText(page, "List last", 4);
  const before = await markup();
  await page.keyboard.press("Tab");

  expect(await caretCell(page)).toEqual([1, 0]);
  expect(await markup()).toBe(before);
});

test("a locked table takes the key, keeps the caret and reports the refusal", async ({
  page,
}) => {
  const table = tableOf(page, "Locked first");
  await caretInText(page, "Locked last", 6);
  await page.keyboard.press("Tab");

  expect(await editorFocused(page)).toBe(true);
  expect(await caretCell(page)).toEqual([0, 1]);
  expect(await cellTexts(table)).toEqual([["Locked first", "Locked last"]]);
  expect(await refusals(page)).toMatchObject([
    { reason: "lock", controls: [{ id: 31, level: "block" }] },
  ]);
});

test("Arrow Down leaves a table from the row Tab added", async ({ page }) => {
  await caretInText(page, "Plain last", 5);
  await page.keyboard.press("Tab");
  await page.keyboard.press("ArrowDown");

  await expect.poll(() => caretCell(page)).toBeNull();
  expect(await editorFocused(page)).toBe(true);
});

test("the row goes to the outer table when the last cell holds another one", async ({
  page,
}) => {
  await caretInText(page, "Outer last", 5);
  await page.keyboard.press("Tab");

  expect(await editorFocused(page)).toBe(true);
  expect(await caretCell(page)).toEqual([1, 0]);
});

test("a table in a footnote gets its row in the footnote", async ({ page }) => {
  await page
    .locator(`.${editorClassNames.sheet} [aria-label="Footnote 1"]`)
    .click();
  const note = page.locator(`.${editorClassNames.noteRowOpen}`);
  await expect(note.locator(".ProseMirror")).toBeVisible();
  await note.getByText("Note last").click();
  await page.keyboard.press("Tab");
  await page.keyboard.type("typed");

  expect(await cellTexts(note.locator("table"))).toEqual([
    ["Note first", "Note last"],
    ["typed", ""],
  ]);
});

test("a table grown from its header row alone breaks across pages", async ({
  page,
}) => {
  await caretInText(page, "Heading last", 5);
  for (let added = 0; added < 60; added += 1) {
    await page.keyboard.press("Tab");
    await page.keyboard.press("Tab");
  }

  await expect(
    tableOf(page, "Heading first").locator(
      `[${editorAttributes.tableRepeatedHeader}]`
    )
  ).toHaveCount(1);
});

test("Shift+Tab in the first cell leaves the paper", async ({ page }) => {
  await caretInText(page, "Plain first", 0);
  await page.keyboard.press("Shift+Tab");
  expect(await editorFocused(page)).toBe(false);
});

for (const mode of ["readOnly", "comment"] as const) {
  test(`Tab in the last cell leaves the paper in ${mode} mode`, async ({
    page,
  }) => {
    await openHarness(page, "table-tab", mode);
    const table = tableOf(page, "Plain first");
    await table.getByText("Plain last").click();
    expect(await editorFocused(page)).toBe(true);
    await page.keyboard.press("Tab");

    expect(await editorFocused(page)).toBe(false);
    expect(await cellTexts(table)).toHaveLength(2);
  });
}
