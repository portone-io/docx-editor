/**
 * Settling, just before export, every name that may be held by one node only.
 *
 * An edit can leave one name standing in two places: splitting a paragraph inside a content
 * control leaves that control in both halves, and dropping a copy of a paragraph carries the
 * original's identifiers along with it. Each name a document must keep unique is one rule here,
 * and the pass walks the blocks once in document order, so the first node to claim a name keeps it
 * and every later claimant gives it up.
 *
 * A name several blocks of the part held when the file arrived is no conflict an edit made, so it
 * is left alone wherever it stands. Settling it would rewrite a block nobody edited.
 *
 * A document nobody broke apart comes back node for node as it was, which is what keeps an
 * unedited block going out as its original XML.
 *
 * The one walk answers two callers: `withUniqueIdentities` hands the writer the settled document
 * and throws over a block that cannot yield, and `identityProblems` runs the same walk for
 * `docx/invariants` and lists those blocks instead, so what the query reports and what the write
 * refuses cannot come apart.
 *
 * A side story is settled by its part rather than by the document: `w14:paraId` is unique within a
 * part (Part 1 §11.3), so `withUniqueStoryIdentities` walks the stories one part holds as one run
 * of blocks, and a name the body or another part holds is not compared. A story the part writes as
 * the bytes it arrived as keeps every name it holds, since no later claimant of one could give it
 * up in bytes nothing rewrites.
 */

import { Fragment, type Mark, type Node as PMNode } from "prosemirror-model";
import { DocxExportError, type DocxExportErrorCode } from "../ooxml/errors";
import { qualify } from "../ooxml/names";
import { parseAttrs } from "../ooxml/tagScan";
import { docxSchema } from "../schema";
import { placeCells, withoutClaimedCells } from "../schema/continuedCells";
import {
  type ControlAttrNames,
  controlAttrsOf,
  OWN_CONTROL_ATTRS,
  WRAPPED_CONTROL_ATTRS,
} from "../schema/controlAttrs";
import { wrappersOf } from "../schema/wrappers";
import { withoutParagraphIds } from "./cloning";
import { copiedControlPrefix, newControlId } from "./sdt";
import type { ImportedBlock } from "./session";

export interface IdentityRule {
  readonly name: string;
  /**
   * The block to write in place of `block`, with every name it claims that `written` already holds
   * given up, and the names it keeps added to `written`. Returns `block` itself when nothing
   * changes. null means the block cannot yield and the export must refuse. A block's children are
   * not visited here; the walker visits them after this call.
   */
  visit(block: PMNode, written: Set<string>): PMNode | null;
  /** The name `block` itself holds, for a rule whose names a file may arrive repeating */
  arrivingName?(block: PMNode): string | null;
}

/**
 * The block a node was opened from, which `docx/exportDocx` writes the original bytes back for.
 * A second node claiming the same block is written from its own attrs instead, and a block that
 * exists only as its original XML has nothing to be written from, so it cannot yield.
 */
export const sourceBlockRule: IdentityRule = {
  name: "sourceBlock",
  visit(block, written) {
    const srcId: unknown = block.attrs.srcId;
    if (typeof srcId !== "string" && typeof srcId !== "number") return block;
    const name = String(srcId);
    if (!written.has(name)) {
      written.add(name);
      return block;
    }
    if (block.type.isInGroup("preserved")) return null;
    return block.type.create(
      { ...block.attrs, srcId: null },
      block.content,
      block.marks
    );
  },
};

const PARA_ID = qualify("w14", "paraId");

/** `ST_LongHexNumber` (§17.18.50): eight hexadecimal digits, spelled in either case */
const LONG_HEX = /^[0-9A-Fa-f]{8}$/;

/**
 * The paragraph identifier this paragraph carries, read as the number it spells so that two
 * spellings of one value are one name. null where there is none, and also where the value is
 * not one [MS-DOCX] §2.6.2.3 allows. This pass leaves invalid input as it came rather than
 * attempting to repair it.
 */
function paragraphIdOf(pAttrs: unknown): number | null {
  if (typeof pAttrs !== "string") return null;
  const value = parseAttrs(pAttrs)?.find(([name]) => name === PARA_ID)?.[1];
  if (value === undefined || !LONG_HEX.test(value)) return null;
  const id = Number.parseInt(value, 16);
  return id > 0 && id < 0x80000000 ? id : null;
}

function paragraphName(block: PMNode): string | null {
  if (block.type !== docxSchema.nodes.paragraph) return null;
  const id = paragraphIdOf(block.attrs.pAttrs);
  return id === null ? null : String(id);
}

/**
 * A later paragraph carrying an identifier already written goes out without one, and without its
 * `w14:textId` too, which may not stand without a `w14:paraId` beside it. The walker reaches the
 * paragraphs inside a table, so the rule reads the one block it is handed.
 */
export const paragraphIdRule: IdentityRule = {
  name: "paragraphId",
  arrivingName: paragraphName,
  visit(block, written) {
    const name = paragraphName(block);
    if (name === null) return block;
    if (!written.has(name)) {
      written.add(name);
      return block;
    }
    return block.type.create(
      { ...block.attrs, pAttrs: withoutParagraphIds(block.attrs.pAttrs) },
      block.content,
      block.marks
    );
  },
};

function sdtMarksOf(node: PMNode): readonly Mark[] {
  return wrappersOf(node, docxSchema.marks.sdt);
}

/**
 * What tells one control apart from another, wherever in the document it turns up. The control
 * around a cell or a row has no key, and its name must not match that of a control numbered 0.
 */
function controlName(
  attrs: Readonly<Record<string, unknown>>,
  names: ControlAttrNames
): string {
  const key: unknown = attrs.key;
  const prefix: unknown = attrs[names.prefix];
  return `${typeof key === "number" ? key : ""} ${typeof prefix === "string" ? prefix : ""}`;
}

/**
 * The opening XML this control goes back out under, null while it is the first claimant of its
 * name and while it carries no opening to rewrite. A control claiming a name already written opens
 * as a copy of itself (`docx/sdt`), whichever of the carriers it stands as.
 */
function claimedPrefix(
  attrs: Readonly<Record<string, unknown>>,
  names: ControlAttrNames,
  written: Set<string>
): string | null {
  const name = controlName(attrs, names);
  const claimed = written.has(name);
  written.add(name);
  const prefix: unknown = attrs[names.prefix];
  if (!claimed || typeof prefix !== "string") return null;
  return copiedControlPrefix(prefix, newControlId());
}

/** One stretch of inline nodes wearing the same control mark */
interface Control {
  mark: Mark;
  /** The mark to wear in its place. null while this is the first time the control goes out */
  copy: Mark | null;
}

function claim(mark: Mark, written: Set<string>): Control {
  const prefix = claimedPrefix(mark.attrs, OWN_CONTROL_ATTRS, written);
  return {
    mark,
    copy:
      prefix === null
        ? null
        : mark.type.create({ ...mark.attrs, sdtPrefix: prefix }),
  };
}

/**
 * The several runs of one control are that one control, so the paragraph's inline nodes are
 * walked here rather than claimed one by one: a control is a stretch of neighbours wearing the
 * same mark, and it is broken in two only where a node without that mark stands between them.
 *
 * A control standing inside another is claimed on its own terms, since either of them may be the
 * one an edit left standing twice. So is a control holding nothing, which carries what it states
 * in its own attributes rather than in a mark (`docx/wrappers`): it is one node rather than
 * a stretch, so the name it claims is read off the node where it stands, under the same attribute
 * names a block carrier is read under.
 */
function rewriteParagraph(paragraph: PMNode, written: Set<string>): PMNode {
  const inline: PMNode[] = [];
  let running: readonly Control[] = [];
  let renamed = false;

  paragraph.forEach((child) => {
    const controls = sdtMarksOf(child).map(
      (mark) =>
        running.find((control) => control.mark.eq(mark)) ?? claim(mark, written)
    );
    running = controls;
    let marks = child.marks;
    for (const control of controls) {
      if (!control.copy) continue;
      renamed = true;
      marks = control.copy.addToSet(control.mark.removeFromSet(marks));
    }
    const names = controlAttrsOf(child);
    const own =
      names === null ? null : claimedPrefix(child.attrs, names, written);
    if (names === null || own === null) {
      inline.push(marks === child.marks ? child : child.mark(marks));
      return;
    }
    renamed = true;
    inline.push(
      child.type.create(
        { ...child.attrs, [names.prefix]: own },
        child.content,
        marks
      )
    );
  });

  return renamed ? paragraph.copy(Fragment.fromArray(inline)) : paragraph;
}

/**
 * A content control cannot cross a paragraph, so splitting a paragraph in the middle of one leaves
 * that same control standing in two, and dropping unmarked text into the middle of one breaks it
 * in two within the paragraph. A control an edit left standing twice one level up - a copy of it
 * pasted, or the container duplicated - is the same case, and the walker reaches a control nested
 * inside another. Each piece after the first opens as a copy with a `w:id` of its own (see
 * `docx/sdt` for what a copy must not carry along).
 *
 * Every carrier `schema/controlAttrs` knows is settled here, the block container, a wrapped cell
 * or row and either node a control holding nothing stands as alike, each read under its own
 * attribute names: a second control claiming the first one's `w:id` is not a shape §17.5.2.18
 * allows, whichever of them carries it.
 */
export const controlRule: IdentityRule = {
  name: "control",
  arrivingName(block) {
    const names = controlAttrsOf(block);
    return names === WRAPPED_CONTROL_ATTRS
      ? controlName(block.attrs, names)
      : null;
  },
  visit(block, written) {
    if (block.type === docxSchema.nodes.paragraph) {
      return rewriteParagraph(block, written);
    }
    const names = controlAttrsOf(block);
    if (!names) return block;
    const prefix = claimedPrefix(block.attrs, names, written);
    return prefix === null
      ? block
      : block.type.create(
          { ...block.attrs, [names.prefix]: prefix },
          block.content,
          block.marks
        );
  },
};

/**
 * A cell continuing a vertical merge belongs to the first merge carrying it (`placeCells`). The
 * writer settles that within one table; a table further down carrying the same cell gives it up
 * here.
 */
export const continuedCellRule: IdentityRule = {
  name: "continuedCell",
  visit(block, written) {
    if (block.type !== docxSchema.nodes.table) return block;
    const settled = withoutClaimedCells(block, written);
    placeCells(settled, written);
    return settled;
  },
};

/**
 * In the order they apply to one block: the source rule first, so that a second claimant of a
 * block is already a rebuilt paragraph by the time the paragraph rule takes its identifier away.
 */
export const IDENTITY_RULES: readonly IdentityRule[] = [
  sourceBlockRule,
  paragraphIdRule,
  controlRule,
  continuedCellRule,
];

/** A block that cannot yield: what the export refuses it with, and where it stands in the document */
export interface IdentityProblem {
  readonly code: DocxExportErrorCode;
  readonly message: string;
  /** The node type standing twice, which `docx/invariants` names in the problem's reason */
  readonly node: string;
  readonly pos: number;
}

function refusalOf(block: PMNode, pos: number): IdentityProblem {
  return {
    code: "unsupported-content",
    message: `a preserved block stands in two places (${block.type.name})`,
    node: block.type.name,
    pos,
  };
}

/** The names each rule finds on more than one of the blocks a part arrived holding */
function repeatedNames(
  arrived: readonly ImportedBlock[],
  rules: readonly IdentityRule[]
): readonly ReadonlySet<string>[] {
  return rules.map(({ arrivingName }) => {
    const seen = new Set<string>();
    const repeated = new Set<string>();
    if (arrivingName === undefined) return repeated;
    const read = (block: PMNode): void => {
      const name = arrivingName(block);
      if (name !== null) (seen.has(name) ? repeated : seen).add(name);
      if (!block.inlineContent) block.children.forEach(read);
    };
    for (const { node } of arrived) read(node);
    return repeated;
  });
}

/** One pass over the blocks: the rules, the names each leaves alone and has written so far, and what to do with a block that cannot yield */
interface Walk {
  readonly rules: readonly IdentityRule[];
  readonly repeated: readonly ReadonlySet<string>[];
  readonly written: readonly Set<string>[];
  readonly refuse: (problem: IdentityProblem) => void;
}

/**
 * The block with every rule applied in turn, each reading what the one before it made of it. A
 * block that cannot yield is handed to `refuse` and stands as it is for the rules after that one.
 */
function visitBlock(block: PMNode, pos: number, walk: Walk): PMNode {
  let current = block;
  for (const [index, rule] of walk.rules.entries()) {
    const name = rule.arrivingName?.(current) ?? null;
    if (name !== null && walk.repeated[index].has(name)) continue;
    const next = rule.visit(current, walk.written[index]);
    if (next === null) {
      walk.refuse(refusalOf(block, pos));
      return current;
    }
    current = next;
  }
  return current;
}

function rewriteBlock(block: PMNode, pos: number, walk: Walk): PMNode {
  const visited = visitBlock(block, pos, walk);
  if (visited.inlineContent || visited.childCount === 0) return visited;
  const children: PMNode[] = [];
  let changed = false;
  visited.forEach((child, offset) => {
    const next = rewriteBlock(child, pos + 1 + offset, walk);
    changed ||= next !== child;
    children.push(next);
  });
  return changed ? visited.copy(Fragment.fromArray(children)) : visited;
}

/** The blocks in document order, and the document itself where nothing changed */
function settle(doc: PMNode, walk: Walk): PMNode {
  const blocks: PMNode[] = [];
  let changed = false;
  doc.forEach((block, offset) => {
    const next = rewriteBlock(block, offset, walk);
    changed ||= next !== block;
    blocks.push(next);
  });
  return changed ? doc.copy(Fragment.fromArray(blocks)) : doc;
}

function unwritten(rules: readonly IdentityRule[]): readonly Set<string>[] {
  return rules.map(() => new Set<string>());
}

function refuseExport(problem: IdentityProblem): never {
  throw new DocxExportError(problem.code, problem.message);
}

/**
 * The document with every later claimant of a name released, in document order. `arrived` is the
 * blocks the body was opened with.
 */
export function withUniqueIdentities(
  doc: PMNode,
  arrived: readonly ImportedBlock[],
  rules: readonly IdentityRule[] = IDENTITY_RULES
): PMNode {
  return settle(doc, {
    rules,
    repeated: repeatedNames(arrived, rules),
    written: unwritten(rules),
    refuse: refuseExport,
  });
}

/**
 * Every block `withUniqueIdentities` would refuse over, in document order, each where it stands;
 * empty when the pass would go through. The pass is run as the export runs it and its settled
 * document is dropped, so a caller asking ahead of the write reads the same refusal it would throw.
 * What arrived is not asked for: `sourceBlockRule` alone refuses, and none of its names arrive
 * repeated.
 */
export function identityProblems(
  doc: PMNode,
  rules: readonly IdentityRule[] = IDENTITY_RULES
): readonly IdentityProblem[] {
  const problems: IdentityProblem[] = [];
  settle(doc, {
    rules,
    repeated: repeatedNames([], rules),
    written: unwritten(rules),
    refuse: (problem) => problems.push(problem),
  });
  return problems;
}

/** A block of a side story that cannot yield */
export interface StoryIdentityProblem extends IdentityProblem {
  /** The story's place in the list the part was handed over as; `pos` stands inside that story */
  readonly story: number;
}

/** One story as its part hands it over to the pass */
export interface StoryToSettle {
  readonly story: PMNode;
  /**
   * Whether the part writes this story as the bytes it arrived as. A frozen story cannot give a
   * name up, since nothing rewrites what it goes out as, so it claims its names ahead of every
   * story that can.
   */
  readonly frozen: boolean;
}

const CLAIMS_ONLY = (): void => {};

function settleStories(
  entries: readonly StoryToSettle[],
  arrived: readonly ImportedBlock[],
  rules: readonly IdentityRule[],
  refuse: (problem: StoryIdentityProblem) => void
): readonly PMNode[] {
  const repeated = repeatedNames(arrived, rules);
  const written = unwritten(rules);
  for (const { story, frozen } of entries) {
    // Nothing is written from this pass over a frozen story; it runs to claim the names, and a
    // block of one that cannot yield is no refusal, because its bytes go back out untouched
    if (frozen)
      settle(story, { rules, repeated, written, refuse: CLAIMS_ONLY });
  }
  return entries.map(({ story, frozen }, index) =>
    frozen
      ? story
      : settle(story, {
          rules,
          repeated,
          written,
          refuse: (problem) => refuse({ ...problem, story: index }),
        })
  );
}

/**
 * The stories one part holds, in the order the part writes them, with every later claimant of a
 * name released. A story holding no such claimant is handed back as the very same node. `arrived`
 * is the blocks of every story the part was opened with.
 */
export function withUniqueStoryIdentities(
  entries: readonly StoryToSettle[],
  arrived: readonly ImportedBlock[],
  rules: readonly IdentityRule[] = IDENTITY_RULES
): readonly PMNode[] {
  return settleStories(entries, arrived, rules, refuseExport);
}

/** Every block `withUniqueStoryIdentities` would refuse over, in the order the part writes them */
export function identityProblemsInStories(
  entries: readonly StoryToSettle[],
  rules: readonly IdentityRule[] = IDENTITY_RULES
): readonly StoryIdentityProblem[] {
  const problems: StoryIdentityProblem[] = [];
  settleStories(entries, [], rules, (problem) => problems.push(problem));
  return problems;
}
