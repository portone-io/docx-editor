/**
 * What every WordprocessingML element the readers may meet is worth keeping as, one sub-table per
 * level of the document.
 *
 * A reader used to know a handful of elements and answer `null` for the rest, and that `null`
 * travelled up through the run and the wrapper until a whole paragraph stood as a placeholder. The
 * table below turns that around: every level has a narrowest preservation of its own - a run child
 * stays inside its run, a paragraph child inside its paragraph, a block stays a block - so an
 * element nobody modelled costs the element and nothing around it.
 *
 * Only `tbl` and `tr` have no node to hold a stranger (`table` holds rows, `tableRow` holds
 * cells), so those two levels demote the table instead, and that is the whole of what demotion is
 * now: this default and a structure a reader could not take apart.
 *
 * A level is a content model of `wml.xsd` rather than an element name, because the same name means
 * different things in different places: `sdt` is a control the paragraph reader unwraps, a cell
 * wrapper under `tr`, a row wrapper under `tbl`, and a block container under the body. Keys are
 * Clark names (`{namespace}localName`) so that `m:oMath` and `w:sdt` sit in one map.
 */

import { M_NS, W_NS } from "../ooxml/names";
import {
  COMMENT_RANGE_MARKERS,
  PERMISSION_MARKERS,
  RANGE_MARKERS,
} from "../ooxml/rangeMarkers";
import type { PreservedDisplay } from "../schema";
import { WRAPPER_KINDS } from "./wrappers";

export type { PreservedDisplay };

export type PreservationTier =
  /** A reader turns it into an editable node */
  | "model"
  /** A range marker: invisible, and its pair and order must survive every edit */
  | "marker"
  /** A trace the producer regenerates: invisible, and an edit may drop it */
  | "ignorable"
  /** A `CT_R` child: kept verbatim inside its run, wearing the run mark */
  | "runContent"
  /** A paragraph child: kept verbatim inside the paragraph */
  | "inline"
  /** A body or cell child: kept verbatim as a block placeholder */
  | "block";

export interface PreservationRule {
  readonly tier: Exclude<PreservationTier, "model">;
  readonly display: PreservedDisplay;
  /** The character a `text` display puts on screen */
  readonly text?: string;
  /**
   * Whether the deletion guard answers for this element: a range marker whose pair must survive,
   * and a field piece whose begin/separate/end order must survive. A container holding one end of
   * a range is guarded whatever its rule says (`./importPreserved`).
   */
  readonly guarded: boolean;
}

export type ElementPolicy = { readonly tier: "model" } | PreservationRule;

/** What a level with no node to hold a stranger answers: the container around it is demoted */
export type DemotionPolicy = { readonly tier: "demote" };

/** The levels a reader walks. Each is a content model of its own in `wml.xsd` */
export type ContentLevel =
  | "body"
  | "sdtContent"
  | "tbl"
  | "tr"
  | "tc"
  | "p"
  | "wrapper"
  | "r";

const MODEL: ElementPolicy = { tier: "model" };
const HIDDEN_MARKER: PreservationRule = {
  tier: "marker",
  display: "hidden",
  guarded: true,
};
const IGNORABLE: PreservationRule = {
  tier: "ignorable",
  display: "hidden",
  guarded: false,
};

function chip(tier: "runContent" | "inline" | "block"): PreservationRule {
  return { tier, display: "chip", guarded: false };
}

const RUN_CHIP = chip("runContent");
const INLINE_CHIP = chip("inline");
const BLOCK_CHIP = chip("block");

/** A field piece: a chip, and one the guard counts, since begin/separate/end stand or fall together */
const FIELD_PIECE: PreservationRule = {
  tier: "runContent",
  display: "chip",
  guarded: true,
};

export function clarkName(el: Element): string {
  return `{${el.namespaceURI ?? ""}}${el.localName}`;
}

function wml(localName: string): string {
  return `{${W_NS}}${localName}`;
}

function rules(
  entries: readonly (readonly [readonly string[], ElementPolicy])[]
): ReadonlyMap<string, ElementPolicy> {
  return new Map(
    entries.flatMap(([names, policy]) =>
      names.map((name): [string, ElementPolicy] => [wml(name), policy])
    )
  );
}

/** `EG_RunLevelElts` containers, which carry content of their own and so are never a marker */
const REVISION_CONTAINERS = ["ins", "del", "moveFrom", "moveTo"];

const MATH = [`{${M_NS}}oMath`, `{${M_NS}}oMathPara`];

/**
 * `EG_RunInnerContent`, plus the run properties the run mark is read from.
 *
 * `lastRenderedPageBreak` is where the producer's own layout put a page boundary last time it
 * drew the document (Part 1 §17.3.3.13), so it is a cache rather than content: kept, invisible,
 * and no reason to refuse an edit that drops it.
 */
const RUN_LEVEL = rules([
  [["rPr", "t", "br", "tab", "drawing"], MODEL],
  [["commentReference", "footnoteReference", "endnoteReference"], MODEL],
  [["lastRenderedPageBreak"], IGNORABLE],
  [["softHyphen"], { tier: "runContent", display: "hidden", guarded: false }],
  [
    ["noBreakHyphen"],
    { tier: "runContent", display: "text", text: "‑", guarded: false },
  ],
  [["cr"], { tier: "runContent", display: "break", guarded: false }],
  // §17.16.18: a complex field is the begin, the instruction and the end read in order, so a
  // piece taken away leaves the rest saying something the file never said
  [["fldChar", "instrText", "delInstrText"], FIELD_PIECE],
  [
    [
      "sym",
      "ptab",
      "pgNum",
      "pict",
      "object",
      "ruby",
      "contentPart",
      "annotationRef",
      "footnoteRef",
      "endnoteRef",
      "separator",
      "continuationSeparator",
      "delText",
      "dayShort",
      "monthShort",
      "yearShort",
      "dayLong",
      "monthLong",
      "yearLong",
    ],
    RUN_CHIP,
  ],
]);

const PARAGRAPH_CHILDREN: readonly (readonly [
  readonly string[],
  ElementPolicy,
])[] = [
  [RANGE_MARKERS, HIDDEN_MARKER],
  [PERMISSION_MARKERS, HIDDEN_MARKER],
  [["proofErr"], IGNORABLE],
  [REVISION_CONTAINERS, INLINE_CHIP],
  [["fldSimple", "smartTag", "customXml", "dir", "bdo", "subDoc"], INLINE_CHIP],
];

/**
 * The elements the wrapper registry takes apart (`docx/wrappers`). They stand last in both levels
 * that take `EG_PContent`, so registering a kind for an element another rule keeps whole - a
 * tracked-change container, a simple field - takes it over rather than being shadowed by that rule.
 */
const WRAPPER_ELEMENTS: readonly string[] = WRAPPER_KINDS.map(
  (kind) => kind.element
);

/** `CT_P`: its properties, `EG_PContent`, and the markers and containers that group reaches */
const PARAGRAPH_LEVEL: ReadonlyMap<string, ElementPolicy> = new Map([
  ...rules([
    [["pPr", "r"], MODEL],
    [COMMENT_RANGE_MARKERS, MODEL],
    ...PARAGRAPH_CHILDREN,
    [WRAPPER_ELEMENTS, MODEL],
  ]),
  ...MATH.map((name): [string, ElementPolicy] => [name, INLINE_CHIP]),
]);

/**
 * The same content model read inside a wrapper the paragraph reader unwrapped.
 *
 * `EG_PContent` is the same list at both levels, and the marks record any nesting of the wrappers
 * in it (`docx/wrappers`), so a control and a link are unwrapped here exactly as they are directly
 * inside the paragraph.
 */
const WRAPPER_LEVEL: ReadonlyMap<string, ElementPolicy> = new Map([
  ...rules([
    [["r"], MODEL],
    [COMMENT_RANGE_MARKERS, MODEL],
    ...PARAGRAPH_CHILDREN,
    [WRAPPER_ELEMENTS, MODEL],
  ]),
  ...MATH.map((name): [string, ElementPolicy] => [name, INLINE_CHIP]),
]);

/**
 * `EG_ContentBlockContent`: what a body, a cell and a control's content all take.
 *
 * A `w:sdt` here is a block content control, which `docx/importSdtBlock` reads as a container of
 * these same children. A control the reader turns down - a type whose content the specification
 * restrains, or one holding something this level has no node for - falls to the level's own
 * narrowest preservation, which is the block placeholder it used to be read as outright.
 */
const BLOCK_CHILDREN: readonly (readonly [readonly string[], ElementPolicy])[] =
  [
    [["p", "tbl", "sdt"], MODEL],
    [RANGE_MARKERS, HIDDEN_MARKER],
    [COMMENT_RANGE_MARKERS, HIDDEN_MARKER],
    [PERMISSION_MARKERS, HIDDEN_MARKER],
    [["proofErr"], IGNORABLE],
    [REVISION_CONTAINERS, BLOCK_CHIP],
    [["customXml"], BLOCK_CHIP],
  ];

/** `EG_BlockLevelElts` is `EG_ContentBlockContent` with `w:altChunk` beside it */
const BLOCK_LEVEL_ELTS: readonly (readonly [
  readonly string[],
  ElementPolicy,
])[] = [...BLOCK_CHILDREN, [["altChunk"], BLOCK_CHIP]];

/** `CT_Body`: `EG_BlockLevelElts` and the section the body closes with */
const BODY_LEVEL: ReadonlyMap<string, ElementPolicy> = new Map([
  ...rules([...BLOCK_LEVEL_ELTS, [["sectPr"], BLOCK_CHIP]]),
  ...MATH.map((name): [string, ElementPolicy] => [name, BLOCK_CHIP]),
]);

/** `CT_Tc`: its properties and the same block content the body takes */
const CELL_LEVEL: ReadonlyMap<string, ElementPolicy> = new Map([
  ...rules([...BLOCK_LEVEL_ELTS, [["tcPr"], MODEL]]),
  ...MATH.map((name): [string, ElementPolicy] => [name, BLOCK_CHIP]),
]);

/**
 * `CT_SdtContentBlock`: `EG_ContentBlockContent`, which is what a body takes without `w:altChunk`
 * and without the closing section (§17.5.2.34).
 */
const SDT_CONTENT_LEVEL: ReadonlyMap<string, ElementPolicy> = new Map([
  ...rules(BLOCK_CHILDREN),
  ...MATH.map((name): [string, ElementPolicy] => [name, BLOCK_CHIP]),
]);

/**
 * `CT_Tbl`: the markers it opens with, its properties, its grid, its rows and a control wrapping
 * one row.
 *
 * A `w:sdt` here is a `CT_SdtRow` (§17.5.2.30), which `docx/importTable` reads onto the row it
 * wraps as the row level reads one onto a cell. A revision container has no node here, so it is
 * left out and the level's default demotes the table around it.
 */
const TABLE_LEVEL = rules([
  [["tblPr", "tblGrid", "tr", "sdt"], MODEL],
  [RANGE_MARKERS, HIDDEN_MARKER],
  [COMMENT_RANGE_MARKERS, HIDDEN_MARKER],
  [PERMISSION_MARKERS, HIDDEN_MARKER],
  [["proofErr"], IGNORABLE],
]);

/** `CT_Row`: its properties, its cells, and a control wrapping one cell */
const ROW_LEVEL = rules([
  [["tblPrEx", "trPr", "tc", "sdt"], MODEL],
  [RANGE_MARKERS, HIDDEN_MARKER],
  [COMMENT_RANGE_MARKERS, HIDDEN_MARKER],
  [PERMISSION_MARKERS, HIDDEN_MARKER],
  [["proofErr"], IGNORABLE],
]);

export const WML_POLICY: Readonly<
  Record<ContentLevel, ReadonlyMap<string, ElementPolicy>>
> = {
  r: RUN_LEVEL,
  p: PARAGRAPH_LEVEL,
  wrapper: WRAPPER_LEVEL,
  body: BODY_LEVEL,
  sdtContent: SDT_CONTENT_LEVEL,
  tc: CELL_LEVEL,
  tbl: TABLE_LEVEL,
  tr: ROW_LEVEL,
};

/** The levels that have a node of their own to keep a stranger in */
export type PreservingLevel = Exclude<ContentLevel, "tbl" | "tr">;

/**
 * The narrowest preservation each of those levels has.
 *
 * It is what an element no sub-table names falls to, and what a reader keeps an element under
 * when the table said `model` and it turned out it could not be read after all.
 */
const LEVEL_PRESERVATION: Readonly<Record<PreservingLevel, PreservationRule>> =
  {
    r: RUN_CHIP,
    p: INLINE_CHIP,
    wrapper: INLINE_CHIP,
    body: BLOCK_CHIP,
    sdtContent: BLOCK_CHIP,
    tc: BLOCK_CHIP,
  };

export function defaultPreservation(level: PreservingLevel): PreservationRule {
  return LEVEL_PRESERVATION[level];
}

const LEVEL_DEFAULTS: Readonly<
  Record<ContentLevel, ElementPolicy | DemotionPolicy>
> = {
  ...LEVEL_PRESERVATION,
  tbl: { tier: "demote" },
  tr: { tier: "demote" },
};

export function policyFor(
  el: Element,
  level: ContentLevel
): ElementPolicy | DemotionPolicy {
  return WML_POLICY[level].get(clarkName(el)) ?? LEVEL_DEFAULTS[level];
}

/**
 * The text one run child puts on screen, or null for a child that puts nothing there.
 *
 * This is where the table's answer becomes text, and a preserved fragment carries it along as the
 * `text` a reader wrote onto it. Everything reading a story as plain text afterwards - a footnote
 * body, a comment body, a header - asks `docx/story`'s `storyLeafText` for that same answer rather
 * than keeping a vocabulary of its own, so the three of them cannot disagree about what a `w:cr`
 * or a `w:noBreakHyphen` reads as.
 */
export function runContentText(el: Element): string | null {
  const policy = policyFor(el, "r");
  if (policy.tier === "model") {
    switch (el.localName) {
      case "t":
        return el.textContent ?? "";
      case "tab":
        return "\t";
      case "br":
        return "\n";
      // A drawing and the three annotation references draw something that is not text
      default:
        return null;
    }
  }
  if (policy.tier === "demote") return null;
  if (policy.display === "break") return "\n";
  return policy.display === "text" ? (policy.text ?? null) : null;
}
