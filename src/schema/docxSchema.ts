/**
 * ProseMirror schema joining preserved DOCX fragments with validated display values. Original XML
 * remains on nodes and marks so untouched content can round-trip verbatim.
 *
 * Every block sits in one of two groups beside `block`. A `modelled` block is one the editor
 * takes apart and writes back out itself, so the writer decides what it says; a `preserved` one
 * goes back out as the XML it arrived as. Which of the two a block is decides how it is written
 * (`docx/serializeBlock`) and how a submitted file is compared against the original
 * (`docx/storyProjection`), so a new block node has to name one of them.
 *
 * `./attrRoles` declares each attr's provenance and comparison role; `attrClasses.test.ts`
 * checks coverage. The plugin guide defines the supported public surface.
 */

import {
  type DOMOutputSpec,
  type Node as PMNode,
  Schema,
} from "prosemirror-model";
import {
  spanCount,
  toBandSizes,
  toCellFormat,
  toCellMargins,
  toColWidth,
  toGridCols,
  toInsideBorders,
  toParagraphFormat,
  toRowFormat,
  toRunFormat,
  toTableFormat,
  toTableStyleConditions,
  toTableWidth,
} from "../model/format";
import {
  ANY_ELEMENT,
  ANY_ELEMENTS,
  ATTRIBUTES,
  acceptRawXml,
  ELEMENT,
  type RawXmlShape,
} from "../ooxml/fragment";
import { toImageExtent, toImageSrc } from "../ooxml/image";
import { editorAttributes, editorClassNames } from "../styles/classNames";
import { DEFAULT_FONT_FALLBACKS } from "../styles/fontStack";
import {
  cellStyle,
  columnWidthPx,
  paragraphStyle,
  rowStyle,
  tableStyle,
} from "../styles/inlineStyle";
import {
  type ContinuedCell,
  continuesMerge,
  toContinuedCells,
} from "./continuedCells";
import {
  controlAttrSpecs,
  controlAttrsFromDom,
  controlClassName,
  controlFactsOf,
  controlToDom,
  OWN_CONTROL_ATTRS,
  PREFIX_DOM_ATTR,
  SDT_BLOCK_NODE,
  SDT_EMPTY_BLOCK_NODE,
  SDT_EMPTY_INLINE_NODE,
  WRAPPED_CONTROL_ATTRS,
} from "./controlAttrs";
import { imageNodeSpec, runMarkSpec } from "./rendering";
import { noteName, type StoryJson } from "./stories";
import { WRAPPER_ATTRS, WRAPPER_GROUP } from "./wrappers";

/** What a document holding no side story carries, shared so that two such documents compare equal */
const NO_STORIES: Readonly<Record<string, StoryJson>> = Object.freeze({});

export { imageNodeSpec, runMarkSpec } from "./rendering";

function isRecord(value: unknown): value is Readonly<Record<string, unknown>> {
  return typeof value === "object" && value !== null;
}

function text(value: unknown): string | undefined {
  return typeof value === "string" ? value : undefined;
}

function numberText(value: unknown): string | undefined {
  return typeof value === "number" ? `${value}` : undefined;
}

function parseInt10(value: string | null, fallback: number): number {
  if (value === null) return fallback;
  const parsed = Number.parseInt(value, 10);
  return Number.isNaN(parsed) ? fallback : parsed;
}

/** Reads back a number that may be absent, which an attribute holding none reads as */
function integerOf(value: string | null): number | null {
  const parsed = Number.parseInt(value ?? "", 10);
  return Number.isNaN(parsed) ? null : parsed;
}

/** Reads back column widths recorded in the `1000,1500` form */
function parseNumberList(value: string | null): number[] {
  if (!value) return [];
  return value
    .split(",")
    .map((entry) => Number.parseFloat(entry))
    .filter((entry) => Number.isFinite(entry));
}

function numberListText(values: number[]): string | undefined {
  return values.length > 0 ? values.join(",") : undefined;
}

function parseJson(value: string | null): unknown {
  if (!value) return null;
  try {
    const parsed: unknown = JSON.parse(value);
    return parsed;
  } catch {
    return null;
  }
}

function formatJson(format: object | null): string | undefined {
  return format ? JSON.stringify(format) : undefined;
}

/** Whether this is a page-splitting break (`<w:br w:type="page"/>`). Read straight from the original attribute text */
export function isPageBreak(brAttrs: unknown): boolean {
  return (
    typeof brAttrs === "string" && /(^|\s)(\w+:)?type="page"/.test(brAttrs)
  );
}

/**
 * The key of the block this came from (`docx/session`), read back as it stands.
 *
 * The nodes whose selector is the attribute itself write an absent key as the empty string, so
 * that reads back as no key rather than as a block of the open document.
 */
function srcIdOf(dom: HTMLElement): string | null {
  const raw = dom.getAttribute("data-src");
  return raw === null || raw === "" ? null : raw;
}

/**
 * Whether every reply a comment carries holds the XML the comment parts take it back as.
 * A reply's thread state goes back out into `word/commentsExtended.xml`
 * (`docx/comments/writing`) rather than into the story, so one smuggling a sibling would write it
 * there. What a reply says is a story of its own and reaches no DOM attribute at all.
 */
function repliesHoldTheirXml(value: unknown): boolean {
  if (!Array.isArray(value)) return true;
  const replies: readonly unknown[] = value;
  return replies.every((reply) => {
    if (!isRecord(reply)) return true;
    return (
      acceptRawXml(ANY_ELEMENT, text(reply.extensionXml) ?? null) !== false
    );
  });
}

/** The continuing cells a drawn cell carries, and `false` where one is not a cell the file could hold */
function continuedCellsFrom(
  dom: HTMLElement
): readonly ContinuedCell[] | null | false {
  const cells = toContinuedCells(parseJson(dom.getAttribute("data-continued")));
  if (cells.length === 0) return null;
  return cells.every(
    ({ xml, trailingXml }) =>
      acceptRawXml(ELEMENT("tc"), xml) !== false &&
      continuesMerge(xml) &&
      acceptRawXml(ANY_ELEMENTS, trailingXml) !== false
  )
    ? cells
    : false;
}

/**
 * A content control's opening tag, with everything it wrapped cut away.
 * `docx/serializeParagraph` and `docx/serializeTable` put back exactly the closing text named here,
 * and `docx/sdt` cuts the tag at the `w:sdtContent` those two write, so the properties are all that
 * may still hang off it.
 */
const SDT_PREFIX: RawXmlShape = {
  kind: "openTag",
  name: "sdt",
  closedBy: "<w:sdtContent/></w:sdt>",
  head: ["sdtPr", "sdtEndPr"],
};

/** A hyperlink's opening tag, closed the same way. `docx/hyperlink` cuts it at the tag itself */
const LINK_PREFIX: RawXmlShape = {
  kind: "openTag",
  name: "hyperlink",
  closedBy: "</w:hyperlink>",
  head: [],
};

/**
 * The raw XML an attr carries, checked against the shape that attr goes back out as.
 *
 * `false` for a fragment that does not hold it, which every rule reading one answers `false` to in
 * turn: the node or mark is then not read at all and its content settles one level plainer, rather
 * than a string the writer would splice into the file arriving in the document.
 */
function rawXml(
  dom: HTMLElement,
  attribute: string,
  shape: RawXmlShape
): string | null | false {
  return acceptRawXml(shape, dom.getAttribute(attribute));
}

/**
 * How a preserved fragment is drawn, baked into the node's attrs when the document is opened
 * (`docx/importPolicy`) so that this layer reads a value rather than a vocabulary.
 *
 * `hidden` puts nothing on screen, `text` draws the character the fragment stands for, `break`
 * ends the line where it stood, and `chip` draws a small box naming the element.
 */
export type PreservedDisplay = "hidden" | "text" | "break" | "chip";

function preservedDisplayOf(value: unknown): PreservedDisplay {
  switch (value) {
    case "text":
      return "text";
    case "break":
      return "break";
    case "chip":
      return "chip";
    default:
      return "hidden";
  }
}

/** The attributes every preserved fragment is drawn with, whatever level it was kept at */
function preservedAttributes(
  node: PMNode,
  className: string
): Record<string, string | undefined> {
  return {
    class: className,
    "data-xml": text(node.attrs.xml),
    "data-element": text(node.attrs.element),
    "data-display": preservedDisplayOf(node.attrs.display),
    "data-text": text(node.attrs.text),
    "data-guarded": node.attrs.guarded === true ? "1" : undefined,
  };
}

/**
 * What one preserved fragment draws.
 *
 * A chip says which element it stands for, and shows the text that element held where it has one,
 * so a field result or a tracked insertion reads on screen as what it is rather than as a gap.
 */
function preservedDom(node: PMNode, className: string): DOMOutputSpec {
  const attributes = preservedAttributes(node, className);
  const display = preservedDisplayOf(node.attrs.display);
  const preview = text(node.attrs.text);
  const element = text(node.attrs.element);
  if (display === "break") return ["span", attributes, ["br"]];
  if (display === "text") return ["span", attributes, preview ?? ""];
  if (display === "chip") {
    return [
      "span",
      { ...attributes, title: element ?? UNKNOWN_PLACEHOLDER },
      preview !== undefined && preview !== "" ? preview : (element ?? "?"),
    ];
  }
  return ["span", attributes];
}

/** What a preserved fragment's attrs read back as, for either of the two nodes that carry one */
function preservedAttrs(dom: HTMLElement): Record<string, unknown> | false {
  const xml = rawXml(dom, "data-xml", ANY_ELEMENT);
  if (xml === false) return false;
  return {
    xml,
    element: dom.getAttribute("data-element"),
    display: preservedDisplayOf(dom.getAttribute("data-display")),
    text: dom.getAttribute("data-text"),
    guarded: dom.getAttribute("data-guarded") === "1",
  };
}

const TABLE_PLACEHOLDER = "Table (unsupported layout, original is preserved)";
const UNKNOWN_PLACEHOLDER =
  "Unsupported content (not editable, original is preserved)";

const TABLE_NAMES = ["w:tbl", "tbl"];

/** What the box standing in for a preserved block says it is standing in for */
function placeholderLabel(name: string | undefined): string {
  return name !== undefined && TABLE_NAMES.includes(name)
    ? TABLE_PLACEHOLDER
    : UNKNOWN_PLACEHOLDER;
}

/**
 * The element name a preserved block stands for, read back as it stands.
 *
 * It is written even where there is none, because the selector recognizing the block is the
 * attribute alongside the class: a stray `div` dragged in or pasted from outside would otherwise
 * settle into the document as a block pointing at an original fragment that does not exist.
 */
function preservedNameOf(dom: HTMLElement): string | null {
  const name = dom.getAttribute("data-name");
  return name === null || name === "" ? null : name;
}

export const docxSchema = new Schema({
  nodes: {
    doc: {
      content: "block+",
      attrs: {
        /**
         * The definitions of the lists started while editing, which the export writes into
         * numbering.xml. Read back through `numbering/listRegistry`.
         */
        newLists: { default: null },
        /**
         * The section properties that close the body: the paper the document's last section is
         * written on, its headers and its page numbering (§17.6.18). Held as the fragment the
         * document wrote, so an untouched document goes back out as the bytes it arrived as.
         * Read through `docx/sections`.
         */
        sectPr: { default: null },
        /**
         * What each side story - a comment's body, a footnote's - currently says, under the key
         * naming it (`./stories`). Read and written through `docx/story`; it never reaches the
         * DOM, so a copy out of the editor carries none of it.
         */
        stories: { default: NO_STORIES },
      },
    },
    paragraph: {
      group: "block modelled",
      content: "inline*",
      // Leading and trailing whitespace carries meaning in docx text, so it is not stripped when the DOM is read back
      whitespace: "pre",
      attrs: {
        srcId: { default: null },
        /** The attribute string of the `<w:p>` opening tag. null when there is none */
        pAttrs: { default: null },
        /** The whole `<w:pPr>...</w:pPr>` XML. null when there is none */
        pPr: { default: null },
        /** Derived paragraph formatting; see `./attrRoles`. */
        format: { default: null },
        /**
         * Derived character formatting drawn on the paragraph so unmarked text inherits it.
         * Its comparison role and provenance are declared in `./attrRoles`.
         */
        styleRun: { default: null },
      },
      toDOM(node) {
        const format = toParagraphFormat(node.attrs.format);
        const styleRun = toRunFormat(node.attrs.styleRun);
        return [
          "p",
          {
            class: editorClassNames.paragraph,
            style: paragraphStyle(format, styleRun),
            "data-src": text(node.attrs.srcId),
            "data-pattrs": text(node.attrs.pAttrs),
            "data-ppr": text(node.attrs.pPr),
            "data-fmt": formatJson(format),
            "data-style-run": formatJson(styleRun),
            [editorAttributes.pageBreakBefore]: format?.pageBreakBefore
              ? ""
              : undefined,
          },
          0,
        ];
      },
      parseDOM: [
        {
          tag: `p.${editorClassNames.paragraph}`,
          getAttrs: (dom) => {
            const pAttrs = rawXml(dom, "data-pattrs", ATTRIBUTES);
            const pPr = rawXml(dom, "data-ppr", ELEMENT("pPr"));
            if (pAttrs === false || pPr === false) return false;
            return {
              srcId: srcIdOf(dom),
              pAttrs,
              pPr,
              format: toParagraphFormat(
                parseJson(dom.getAttribute("data-fmt"))
              ),
              styleRun: toRunFormat(
                parseJson(dom.getAttribute("data-style-run"))
              ),
            };
          },
        },
      ],
    },
    /**
     * A table carries the original `<w:tblPr>` and `<w:tblGrid>` untouched, and when an
     * edited table is written back the new XML is built from those two.
     */
    table: {
      group: "block modelled",
      content: "tableRow+",
      tableRole: "table",
      isolating: true,
      attrs: {
        srcId: { default: null },
        /** The attribute string of the `<w:tbl>` opening tag */
        tblAttrs: { default: null },
        /** The whole `<w:tblPr>...</w:tblPr>` XML */
        tblPr: { default: null },
        /** The table width read out of tblPr */
        tblW: { default: null },
        /** The `w:gridCol` widths (dxa) in order */
        gridCols: { default: [] },
        /**
         * The whole `<w:tblGridChange>...</w:tblGridChange>` XML, the record of the grid this
         * table had before it was last revised. Carried as it arrived because the grid around it
         * is rebuilt from `gridCols`, and CT_TblGrid takes it after the columns however wide
         * those turn out to be (ECMA-376 Part 1 17.4.48)
         */
        gridChange: { default: null },
        format: { default: null },
        /** The lines between cells the table style laid down, so an edit can derive them again */
        styleInside: { default: null },
        /** The cell margins the table style laid down, carried along for the same reason */
        styleCellMargins: { default: null },
        /**
         * What the table style dresses each part of a table with (`w:tblStylePr`), by the part it
         * covers. Which of them a cell takes is worked out from where it sits and the table's own
         * `w:tblLook`, so an edit that moves the grid derives them again
         */
        styleConditions: { default: null },
        /** How many rows and columns one band of the table style is made of */
        styleBands: { default: null },
        /**
         * The markers that stood between this table's rows: the ones ahead of the first row
         * (`docx/importTable`). They are invisible and belong to no row, so they ride along on
         * the table and go back where they stood
         */
        leadingXml: { default: null },
      },
      toDOM(node) {
        const format = toTableFormat(node.attrs.format);
        const width = toTableWidth(node.attrs.tblW);
        const gridCols = toGridCols(node.attrs.gridCols);
        const attrs = {
          class: editorClassNames.table,
          style: tableStyle(format, width),
          "data-src": text(node.attrs.srcId),
          "data-tblattrs": text(node.attrs.tblAttrs),
          "data-tblpr": text(node.attrs.tblPr),
          "data-tblw": formatJson(width),
          "data-cols": numberListText(gridCols),
          "data-gridchange": text(node.attrs.gridChange),
          "data-fmt": formatJson(format),
          "data-style-inside": formatJson(
            toInsideBorders(node.attrs.styleInside)
          ),
          "data-style-margins": formatJson(
            toCellMargins(node.attrs.styleCellMargins)
          ),
          "data-style-conditions": formatJson(
            toTableStyleConditions(node.attrs.styleConditions)
          ),
          "data-style-bands": formatJson(toBandSizes(node.attrs.styleBands)),
          "data-leading": text(node.attrs.leadingXml),
        };
        const body = ["tbody", 0];
        if (gridCols.length === 0) return ["table", attrs, body];
        const cols = gridCols.map((dxa) => [
          "col",
          { style: `width:${columnWidthPx(dxa)}px` },
        ]);
        return ["table", attrs, ["colgroup", ...cols], body];
      },
      parseDOM: [
        // `data-cols` carries the column widths, so the colgroup we drew is not read back
        { tag: "colgroup", ignore: true },
        {
          tag: `table.${editorClassNames.table}`,
          getAttrs: (dom) => {
            const tblAttrs = rawXml(dom, "data-tblattrs", ATTRIBUTES);
            const tblPr = rawXml(dom, "data-tblpr", ELEMENT("tblPr"));
            const gridChange = rawXml(
              dom,
              "data-gridchange",
              ELEMENT("tblGridChange")
            );
            const leadingXml = rawXml(dom, "data-leading", ANY_ELEMENTS);
            if (
              tblAttrs === false ||
              tblPr === false ||
              gridChange === false ||
              leadingXml === false
            ) {
              return false;
            }
            return {
              srcId: srcIdOf(dom),
              tblAttrs,
              tblPr,
              tblW: toTableWidth(parseJson(dom.getAttribute("data-tblw"))),
              gridCols: parseNumberList(dom.getAttribute("data-cols")),
              gridChange,
              format: toTableFormat(parseJson(dom.getAttribute("data-fmt"))),
              styleInside: toInsideBorders(
                parseJson(dom.getAttribute("data-style-inside"))
              ),
              styleCellMargins: toCellMargins(
                parseJson(dom.getAttribute("data-style-margins"))
              ),
              styleConditions: toTableStyleConditions(
                parseJson(dom.getAttribute("data-style-conditions"))
              ),
              styleBands: toBandSizes(
                parseJson(dom.getAttribute("data-style-bands"))
              ),
              leadingXml,
            };
          },
        },
      ],
    },
    tableRow: {
      content: "tableCell+",
      tableRole: "row",
      attrs: {
        /** What `continuedCells` names this row by, and null for a row no such cell was read in */
        key: { default: null },
        /** The attribute string of the `<w:tr>` opening tag */
        trAttrs: { default: null },
        /** The whole `<w:tblPrEx>...</w:tblPrEx>` XML, carried along without being read */
        tblPrEx: { default: null },
        /** The whole `<w:trPr>...</w:trPr>` XML */
        trPr: { default: null },
        format: { default: null },
        /**
         * What the content control this row sat inside states (`CT_SdtRow`, §17.5.2.30), under the
         * same `sdt`-prefixed names a wrapped cell carries (`./controlAttrs`), since both are one
         * node the file put a `w:sdt` around.
         */
        ...controlAttrSpecs(WRAPPED_CONTROL_ATTRS),
        /** The markers that stood ahead of this row's first cell (`docx/importTable`) */
        leadingXml: { default: null },
        /** The markers that stood between this row and the next one, under the table */
        trailingXml: { default: null },
      },
      toDOM(node) {
        const format = toRowFormat(node.attrs.format);
        const control = controlFactsOf(WRAPPED_CONTROL_ATTRS, node.attrs);
        return [
          "tr",
          {
            class: controlClassName(
              control,
              editorClassNames.tableRow,
              editorClassNames.rowLocked
            ),
            style: rowStyle(format),
            "data-key": numberText(node.attrs.key),
            "data-trattrs": text(node.attrs.trAttrs),
            "data-tblprex": text(node.attrs.tblPrEx),
            "data-trpr": text(node.attrs.trPr),
            "data-fmt": formatJson(format),
            ...controlToDom(control),
            "data-leading": text(node.attrs.leadingXml),
            "data-trailing": text(node.attrs.trailingXml),
          },
          0,
        ];
      },
      parseDOM: [
        {
          tag: "tr",
          getAttrs: (dom) => {
            const trAttrs = rawXml(dom, "data-trattrs", ATTRIBUTES);
            const tblPrEx = rawXml(dom, "data-tblprex", ELEMENT("tblPrEx"));
            const trPr = rawXml(dom, "data-trpr", ELEMENT("trPr"));
            const sdtPrefix = rawXml(dom, PREFIX_DOM_ATTR, SDT_PREFIX);
            const leadingXml = rawXml(dom, "data-leading", ANY_ELEMENTS);
            const trailingXml = rawXml(dom, "data-trailing", ANY_ELEMENTS);
            if (
              trAttrs === false ||
              tblPrEx === false ||
              trPr === false ||
              sdtPrefix === false ||
              leadingXml === false ||
              trailingXml === false
            ) {
              return false;
            }
            return {
              key: integerOf(dom.getAttribute("data-key")),
              trAttrs,
              tblPrEx,
              trPr,
              format: toRowFormat(parseJson(dom.getAttribute("data-fmt"))),
              ...controlAttrsFromDom(WRAPPED_CONTROL_ATTRS, dom, sdtPrefix),
              leadingXml,
              trailingXml,
            };
          },
        },
      ],
    },
    /**
     * A vertically merged cell exists only as the one cell that starts the merge, and
     * `rowspan` counts how many rows it covers.
     * The cells the file wrote on the continuing rows are carried in `continuedCells`.
     */
    tableCell: {
      content: "block+",
      tableRole: "cell",
      isolating: true,
      attrs: {
        colspan: { default: 1 },
        rowspan: { default: 1 },
        colwidth: { default: null },
        /** The attribute string of the `<w:tc>` opening tag */
        tcAttrs: { default: null },
        /** The whole `<w:tcPr>...</w:tcPr>` XML. It still holds the original vMerge and gridSpan */
        tcPr: { default: null },
        /** The cell width read out of tcPr */
        tcW: { default: null },
        format: { default: null },
        /**
         * What the content control this cell sat inside states, under names of its own so that it
         * stands beside the cell's (`./controlAttrs`). The lock's two clauses mean the same as
         * `contentsLocked` and `deletionLocked` on the sdt mark, and all of them only ever stand
         * alongside an `sdtPrefix`, since the control's own XML is where they are read from.
         */
        ...controlAttrSpecs(WRAPPED_CONTROL_ATTRS),
        /** The markers that stood between this cell and the next one, under the row */
        trailingXml: { default: null },
        /** The cells the vertical merge starting here continues in (`./continuedCells`) */
        continuedCells: { default: null },
      },
      toDOM(node) {
        const format = toCellFormat(node.attrs.format);
        const colspan = spanCount(node.attrs.colspan);
        const rowspan = spanCount(node.attrs.rowspan);
        const colwidth = toColWidth(node.attrs.colwidth);
        const control = controlFactsOf(WRAPPED_CONTROL_ATTRS, node.attrs);
        return [
          "td",
          {
            class: controlClassName(
              control,
              editorClassNames.tableCell,
              editorClassNames.cellLocked
            ),
            style: cellStyle(format),
            colspan: colspan > 1 ? `${colspan}` : undefined,
            rowspan: rowspan > 1 ? `${rowspan}` : undefined,
            "data-colwidth": colwidth ? numberListText(colwidth) : undefined,
            "data-tcattrs": text(node.attrs.tcAttrs),
            "data-tcpr": text(node.attrs.tcPr),
            "data-tcw": formatJson(toTableWidth(node.attrs.tcW)),
            "data-fmt": formatJson(format),
            ...controlToDom(control),
            "data-trailing": text(node.attrs.trailingXml),
            "data-continued": formatJson(node.attrs.continuedCells),
          },
          0,
        ];
      },
      parseDOM: [
        {
          tag: "td",
          getAttrs: (dom) => {
            const tcAttrs = rawXml(dom, "data-tcattrs", ATTRIBUTES);
            const tcPr = rawXml(dom, "data-tcpr", ELEMENT("tcPr"));
            const sdtPrefix = rawXml(dom, PREFIX_DOM_ATTR, SDT_PREFIX);
            const trailingXml = rawXml(dom, "data-trailing", ANY_ELEMENTS);
            const continuedCells = continuedCellsFrom(dom);
            if (
              tcAttrs === false ||
              tcPr === false ||
              sdtPrefix === false ||
              trailingXml === false ||
              continuedCells === false
            ) {
              return false;
            }
            return {
              colspan: parseInt10(dom.getAttribute("colspan"), 1),
              rowspan: parseInt10(dom.getAttribute("rowspan"), 1),
              colwidth: toColWidth(
                parseNumberList(dom.getAttribute("data-colwidth"))
              ),
              tcAttrs,
              tcPr,
              tcW: toTableWidth(parseJson(dom.getAttribute("data-tcw"))),
              format: toCellFormat(parseJson(dom.getAttribute("data-fmt"))),
              ...controlAttrsFromDom(WRAPPED_CONTROL_ATTRS, dom, sdtPrefix),
              trailingXml,
              continuedCells,
            };
          },
        },
      ],
    },
    /**
     * The blocks a block-level content control (`w:sdt` under the body, a cell, or another
     * control) holds, as a container of its own.
     *
     * How deeply controls are nested is what the tree says here, where the inline mark has to
     * carry it as `depth`, since several marks stand on one and the same text.
     */
    [SDT_BLOCK_NODE]: {
      group: "block modelled",
      content: "block+",
      // A control may be deleted whole when its lock allows it, so it has to be selectable; it is
      // not isolating, because an isolating node is one a deletion cannot reach across at all
      selectable: true,
      attrs: {
        /**
         * The fragment of the session this control was opened from, as a table names its own.
         * null for one opened inside a cell or inside another control, which was never a fragment
         * of its own.
         */
        srcId: { default: null },
        /** Which control of the document this is, counted as the file was opened (`docx/wrappers`) */
        key: { default: 0 },
        /**
         * What the control states, under the same names the inline mark carries them by
         * (`./controlAttrs`): the opening XML of the `<w:sdt>`, the two clauses of its lock,
         * whether it is a `w:group`, and what it says about outliving an edit of its contents
         * (`editor/plugins/controlLifecycle`).
         */
        ...controlAttrSpecs(OWN_CONTROL_ATTRS),
      },
      toDOM(node) {
        const control = controlFactsOf(OWN_CONTROL_ATTRS, node.attrs);
        return [
          "div",
          {
            class: controlClassName(
              control,
              editorClassNames.sdtBlock,
              editorClassNames.sdtLocked
            ),
            "data-src": text(node.attrs.srcId),
            "data-key": numberText(node.attrs.key),
            ...controlToDom(control),
          },
          0,
        ];
      },
      parseDOM: [
        {
          tag: `div.${editorClassNames.sdtBlock}`,
          getAttrs: (dom) => {
            const prefix = rawXml(dom, PREFIX_DOM_ATTR, SDT_PREFIX);
            // With no opening tag to put back there is no control left to write out
            if (prefix === null || prefix === false) return false;
            return {
              srcId: srcIdOf(dom),
              key: parseInt10(dom.getAttribute("data-key"), 0),
              ...controlAttrsFromDom(OWN_CONTROL_ATTRS, dom, prefix),
            };
          },
        },
      ],
    },
    /**
     * A content control holding nothing at all, which is a `w:sdtContent` with no element inside
     * it or none written at all (§17.5.2.34).
     *
     * It is no container: `block+` has no way to say "nothing", and a paragraph made up for it
     * would write a blank line the file never held. So it stands as an atom that draws nothing,
     * which is what a server's condition-failed clause is meant to look like, and what it states
     * about itself rides back out in the same attributes the container carries.
     */
    [SDT_EMPTY_BLOCK_NODE]: {
      group: "block modelled",
      atom: true,
      // It draws nothing, so a node selection would put the user in a state with nothing on screen
      // to show it: it goes with a stretch that covers it instead
      selectable: false,
      attrs: {
        /**
         * The fragment of the session this control was opened from, as the container names its
         * own. null for one opened inside a cell or inside another control.
         */
        srcId: { default: null },
        /** Which control of the document this is, counted as the file was opened (`docx/wrappers`) */
        key: { default: 0 },
        /** What the control states, under the names the container carries them by (`./controlAttrs`) */
        ...controlAttrSpecs(OWN_CONTROL_ATTRS),
      },
      toDOM(node) {
        const control = controlFactsOf(OWN_CONTROL_ATTRS, node.attrs);
        return [
          "div",
          {
            class: controlClassName(
              control,
              editorClassNames.sdtEmpty,
              editorClassNames.sdtLocked
            ),
            "data-src": text(node.attrs.srcId),
            "data-key": numberText(node.attrs.key),
            ...controlToDom(control),
          },
        ];
      },
      parseDOM: [
        {
          tag: `div.${editorClassNames.sdtEmpty}`,
          getAttrs: (dom) => {
            const prefix = rawXml(dom, PREFIX_DOM_ATTR, SDT_PREFIX);
            // With no opening tag to put back there is no control left to write out
            if (prefix === null || prefix === false) return false;
            return {
              srcId: srcIdOf(dom),
              key: parseInt10(dom.getAttribute("data-key"), 0),
              ...controlAttrsFromDom(OWN_CONTROL_ATTRS, dom, prefix),
            };
          },
        },
      ],
    },
    /**
     * The one node a block the editor has no model for stands as, wherever it stood: under the
     * body, or inside a table cell.
     *
     * Which of the two it came from is what it carries the original as. A body block is one of the
     * fragments the session holds, so it names that fragment and the bytes go back out untouched;
     * a block inside a cell was never a fragment of its own, so it carries its XML with it.
     *
     * `display` says whether anything of it is on screen. A range marker draws nothing - it stands
     * between blocks and marks a spot rather than holding content - while a table nobody could take
     * apart draws a box saying so.
     */
    rawBlock: {
      group: "block preserved",
      atom: true,
      selectable: false,
      attrs: {
        /** The element, verbatim, for a block the session holds no fragment of */
        xml: { default: null },
        /** The fragment of the session this block was opened from */
        srcId: { default: null },
        /** The original element name (for example `w:tbl`) */
        name: { default: null },
        display: { default: "chip" },
        /** Whether the deletion guard answers for this block (`./preservedGuards`) */
        guarded: { default: false },
      },
      toDOM(node) {
        const name = text(node.attrs.name);
        const display = preservedDisplayOf(node.attrs.display);
        const attributes = {
          class: editorClassNames.rawBlock,
          "data-xml": text(node.attrs.xml),
          "data-src": text(node.attrs.srcId) ?? "",
          "data-name": name ?? "",
          "data-display": display,
          "data-guarded": node.attrs.guarded === true ? "1" : undefined,
        };
        if (display !== "chip") return ["div", attributes];
        return ["div", attributes, placeholderLabel(name)];
      },
      parseDOM: [
        {
          tag: `div.${editorClassNames.rawBlock}[data-name]`,
          getAttrs: (dom) => {
            const xml = rawXml(dom, "data-xml", ANY_ELEMENT);
            if (xml === false) return false;
            return {
              xml,
              srcId: srcIdOf(dom),
              name: preservedNameOf(dom),
              display: preservedDisplayOf(dom.getAttribute("data-display")),
              guarded: dom.getAttribute("data-guarded") === "1",
            };
          },
        },
      ],
    },
    hardBreak: {
      group: "inline",
      inline: true,
      marks: "run wrapper",
      attrs: { brAttrs: { default: null } },
      toDOM(node) {
        return [
          "br",
          {
            "data-battrs": text(node.attrs.brAttrs),
            [editorAttributes.breakType]: isPageBreak(node.attrs.brAttrs)
              ? "page"
              : undefined,
          },
        ];
      },
      parseDOM: [
        {
          tag: "br",
          getAttrs: (dom) => {
            const brAttrs = rawXml(dom, "data-battrs", ATTRIBUTES);
            return brAttrs === false ? false : { brAttrs };
          },
        },
      ],
    },
    /**
     * `src` carries the bytes themselves as a data URL (see `docx/media` for why), and
     * `extent` the size the drawing records, in EMU.
     * An imported image also holds its whole original `<w:drawing>` XML, so an image
     * nobody touched goes back out byte for byte and a resize rewrites nothing but the
     * two extents. An image inserted during editing has no such XML, and the export
     * builds a drawing for it from the bytes.
     */
    image: {
      group: "inline",
      inline: true,
      draggable: true,
      marks: "run wrapper",
      attrs: {
        /** The image bytes as a data URL */
        src: { default: null },
        /** The display size in EMU, as `{ cx, cy }` */
        extent: { default: null },
        /** The alternative text from `wp:docPr descr`. null when there is none */
        alt: { default: null },
        /** The whole original `<w:drawing>` XML. null for an image inserted during editing */
        xml: { default: null },
      },
      toDOM(node) {
        return imageNodeSpec(node.attrs);
      },
      parseDOM: [
        {
          tag: `img.${editorClassNames.image}`,
          getAttrs: (dom) => {
            const xml = rawXml(dom, "data-xml", ELEMENT("drawing"));
            if (xml === false) return false;
            return {
              src: toImageSrc(dom.getAttribute("src")),
              extent: toImageExtent(parseJson(dom.getAttribute("data-extent"))),
              alt: dom.getAttribute("alt") || null,
              xml,
            };
          },
        },
      ],
    },
    commentStart: {
      group: "inline",
      inline: true,
      atom: true,
      selectable: false,
      marks: "wrapper",
      attrs: {
        id: { default: null },
        xml: { default: null },
      },
      toDOM(node) {
        return [
          "span",
          {
            class: editorClassNames.commentMarker,
            "data-comment-marker": "start",
            "data-comment-id": text(node.attrs.id),
            "data-xml": text(node.attrs.xml),
          },
        ];
      },
      parseDOM: [
        {
          tag: `span.${editorClassNames.commentMarker}[data-comment-marker="start"]`,
          getAttrs: (dom) => {
            const xml = rawXml(dom, "data-xml", ELEMENT("commentRangeStart"));
            if (xml === false) return false;
            return { id: dom.getAttribute("data-comment-id"), xml };
          },
        },
      ],
    },
    commentEnd: {
      group: "inline",
      inline: true,
      atom: true,
      selectable: false,
      marks: "wrapper",
      attrs: {
        id: { default: null },
        xml: { default: null },
      },
      toDOM(node) {
        return [
          "span",
          {
            class: editorClassNames.commentMarker,
            "data-comment-marker": "end",
            "data-comment-id": text(node.attrs.id),
            "data-xml": text(node.attrs.xml),
          },
        ];
      },
      parseDOM: [
        {
          tag: `span.${editorClassNames.commentMarker}[data-comment-marker="end"]`,
          getAttrs: (dom) => {
            const xml = rawXml(dom, "data-xml", ELEMENT("commentRangeEnd"));
            if (xml === false) return false;
            return { id: dom.getAttribute("data-comment-id"), xml };
          },
        },
      ],
    },
    commentReference: {
      group: "inline",
      inline: true,
      atom: true,
      selectable: false,
      marks: "run wrapper",
      attrs: {
        id: { default: null },
        referenceXml: { default: null },
        author: { default: null },
        // The identity behind the display name, read from and written to the people part. Null for
        // a comment nobody's identity is recorded for, which every comment made in Word is here
        authorId: { default: null },
        initials: { default: null },
        date: { default: null },
        paraId: { default: null },
        resolved: { default: false },
        extensionXml: { default: null },
        threadImported: { default: false },
        replies: { default: [] },
        // `date` is the author's wall clock and `dateUtc` the instant (`docx/comments/dates`)
        durableId: { default: null },
        dateUtc: { default: null },
      },
      toDOM(node) {
        return [
          "span",
          {
            class: editorClassNames.commentMarker,
            "data-comment-marker": "reference",
            "data-comment-id": text(node.attrs.id),
            "data-reference-xml": text(node.attrs.referenceXml),
            "data-comment-author": text(node.attrs.author),
            "data-comment-author-id": text(node.attrs.authorId),
            "data-comment-initials": text(node.attrs.initials),
            "data-comment-date": text(node.attrs.date),
            "data-comment-para-id": text(node.attrs.paraId),
            "data-comment-resolved":
              node.attrs.resolved === true ? "1" : undefined,
            "data-comment-extension-xml": text(node.attrs.extensionXml),
            "data-comment-thread-imported":
              node.attrs.threadImported === true ? "1" : undefined,
            "data-comment-replies": JSON.stringify(node.attrs.replies ?? []),
            "data-comment-durable-id": text(node.attrs.durableId),
            "data-comment-date-utc": text(node.attrs.dateUtc),
          },
        ];
      },
      parseDOM: [
        {
          tag: `span.${editorClassNames.commentMarker}[data-comment-marker="reference"]`,
          getAttrs: (dom) => {
            const referenceXml = rawXml(
              dom,
              "data-reference-xml",
              ELEMENT("commentReference")
            );
            // The extended properties are a `w15:commentEx`, and `w15` is a namespace nothing
            // this far down knows, so the element is held to its shape alone
            const extensionXml = rawXml(
              dom,
              "data-comment-extension-xml",
              ANY_ELEMENT
            );
            const replies =
              parseJson(dom.getAttribute("data-comment-replies")) ?? [];
            if (
              referenceXml === false ||
              extensionXml === false ||
              !repliesHoldTheirXml(replies)
            ) {
              return false;
            }
            return {
              id: dom.getAttribute("data-comment-id"),
              referenceXml,
              author: dom.getAttribute("data-comment-author"),
              authorId: dom.getAttribute("data-comment-author-id"),
              initials: dom.getAttribute("data-comment-initials"),
              date: dom.getAttribute("data-comment-date"),
              paraId: dom.getAttribute("data-comment-para-id"),
              resolved: dom.getAttribute("data-comment-resolved") === "1",
              extensionXml,
              threadImported:
                dom.getAttribute("data-comment-thread-imported") === "1",
              replies,
              durableId: dom.getAttribute("data-comment-durable-id"),
              dateUtc: dom.getAttribute("data-comment-date-utc"),
            };
          },
        },
      ],
    },
    noteReference: {
      group: "inline",
      inline: true,
      atom: true,
      selectable: false,
      marks: "run wrapper",
      attrs: {
        kind: { default: "footnote" },
        id: { default: null },
        label: { default: "?" },
        customMarkFollows: { default: false },
        referenceXml: { default: null },
      },
      toDOM(node) {
        const label = text(node.attrs.label) ?? "?";
        return [
          "sup",
          {
            class: editorClassNames.noteReference,
            "data-note-kind": text(node.attrs.kind),
            "data-note-id": text(node.attrs.id),
            "data-note-label": label,
            "data-custom-mark-follows":
              node.attrs.customMarkFollows === true ? "1" : undefined,
            "data-reference-xml": text(node.attrs.referenceXml),
            "aria-label": noteName(
              node.attrs.kind === "endnote" ? "endnote" : "footnote",
              label
            ),
          },
          node.attrs.customMarkFollows === true ? "" : label,
        ];
      },
      parseDOM: [
        {
          tag: `sup.${editorClassNames.noteReference}`,
          getAttrs: (dom) => {
            const referenceXml = rawXml(
              dom,
              "data-reference-xml",
              ELEMENT("footnoteReference", "endnoteReference")
            );
            if (referenceXml === false) return false;
            return {
              kind:
                dom.getAttribute("data-note-kind") === "endnote"
                  ? "endnote"
                  : "footnote",
              id: dom.getAttribute("data-note-id"),
              label: dom.getAttribute("data-note-label") ?? "?",
              customMarkFollows:
                dom.getAttribute("data-custom-mark-follows") === "1",
              referenceXml,
            };
          },
        },
      ],
    },
    /**
     * One child of a run the editor has no node for, kept as the XML it came as.
     *
     * It wears the run mark, so it is written back inside the same `<w:r>` as the text beside it,
     * which is where `EG_RunInnerContent` says it may stand.
     */
    rawRunContent: {
      group: "inline",
      inline: true,
      atom: true,
      marks: "run wrapper",
      attrs: {
        xml: { default: null },
        /** The local name of the element, for example `fldChar` */
        element: { default: null },
        display: { default: "hidden" },
        /** What a `text` display draws, and the preview a chip shows */
        text: { default: null },
        /** Whether the deletion guard answers for this fragment (`schema/preservedGuards`) */
        guarded: { default: false },
      },
      toDOM(node) {
        return preservedDom(node, editorClassNames.rawRunContent);
      },
      parseDOM: [
        {
          tag: `span.${editorClassNames.rawRunContent}`,
          getAttrs: preservedAttrs,
        },
      ],
    },
    /**
     * A content control holding nothing that the file wrote inside a paragraph, which is the
     * `sdtEmpty` node's inline counterpart (§17.5.2.34).
     *
     * The inline control is otherwise a mark on the runs it wrapped (`./wrappers`), and a control
     * holding no run leaves a mark nothing to sit on. So it stands as an atom of its own, taking
     * no width between the words either side of it, and what it states about itself rides back out
     * in the attributes every other carrier uses.
     *
     * It wears the wrapper marks rather than carrying a `depth` of its own: what it stands inside
     * is what has to close around it on export, while the control it is has nothing to nest.
     */
    [SDT_EMPTY_INLINE_NODE]: {
      group: "inline",
      inline: true,
      atom: true,
      marks: "wrapper",
      // No selection settles on it, for the reason `sdtEmpty` above states
      selectable: false,
      attrs: {
        /** Which control of the document this is, counted as the file was opened (`docx/wrappers`) */
        key: { default: 0 },
        /** What the control states, under the names every carrier holds them by (`./controlAttrs`) */
        ...controlAttrSpecs(OWN_CONTROL_ATTRS),
      },
      toDOM(node) {
        const control = controlFactsOf(OWN_CONTROL_ATTRS, node.attrs);
        return [
          "span",
          {
            class: controlClassName(
              control,
              editorClassNames.sdtEmptyInline,
              editorClassNames.sdtLocked
            ),
            "data-key": numberText(node.attrs.key),
            ...controlToDom(control),
          },
        ];
      },
      parseDOM: [
        {
          tag: `span.${editorClassNames.sdtEmptyInline}`,
          getAttrs: (dom) => {
            const prefix = rawXml(dom, PREFIX_DOM_ATTR, SDT_PREFIX);
            // With no opening tag to put back there is no control left to write out
            if (prefix === null || prefix === false) return false;
            return {
              key: parseInt10(dom.getAttribute("data-key"), 0),
              ...controlAttrsFromDom(OWN_CONTROL_ATTRS, dom, prefix),
            };
          },
        },
      ],
    },
    /**
     * A run holding no characters (`<w:r>` with nothing but its properties and empty `w:t`).
     *
     * It wears the run mark, so its formatting stays in the model as a place text can be written
     * into (`editor/formatSource`). Where its own properties paint a background it is drawn as a
     * short blank in that colour, which Word does not draw (`spec/notes/formattingHierarchy.md`);
     * any other takes no width.
     */
    emptyRun: {
      group: "inline",
      inline: true,
      atom: true,
      marks: "run wrapper",
      // It holds nothing to select: a click puts the caret beside it, where text written fills it
      selectable: false,
      attrs: {
        /**
         * The run as it came, written back as it stands while the run mark is the one it was read
         * with. null for one the file did not hold
         */
        xml: { default: null },
      },
      toDOM(node) {
        return [
          "span",
          {
            class: editorClassNames.emptyRun,
            "data-xml": text(node.attrs.xml),
          },
        ];
      },
      parseDOM: [
        {
          tag: `span.${editorClassNames.emptyRun}`,
          getAttrs: (dom) => {
            const xml = rawXml(dom, "data-xml", ELEMENT("r"));
            return xml === false ? false : { xml };
          },
        },
      ],
    },
    /** The node that carries a non-run element inside a paragraph (a bookmark, for instance) exactly as it came */
    rawInline: {
      group: "inline",
      inline: true,
      atom: true,
      marks: "wrapper",
      attrs: {
        xml: { default: null },
        /** The local name of the element */
        element: { default: null },
        display: { default: "hidden" },
        text: { default: null },
        guarded: { default: false },
      },
      toDOM(node) {
        return preservedDom(node, editorClassNames.rawInline);
      },
      parseDOM: [
        {
          tag: `span.${editorClassNames.rawInline}`,
          getAttrs: preservedAttrs,
        },
      ],
    },
    text: { group: "inline" },
  },
  marks: {
    /**
     * The content control (`w:sdt`) a stretch of inline content sits inside.
     *
     * It is declared ahead of the run mark on purpose: the mark declared first is drawn
     * outside on screen, so one control can hold the several runs it wrapped in the file.
     * It is declared ahead of the other wrappers for the same reason, which is what settles
     * the nesting of two wrappers written at one and the same depth (`./wrappers`).
     */
    sdt: {
      group: WRAPPER_GROUP,
      // A character typed against either edge of the control belongs outside it
      inclusive: false,
      // §17.5.2.17 has a control hold a control, so a second one does not replace the first:
      // which stands inside which is what `depth` says (`./wrappers`)
      excludes: "",
      attrs: {
        ...WRAPPER_ATTRS,
        /**
         * What the control states, under the names a block-level control carries them by too
         * (`./controlAttrs`): the opening XML of the `<w:sdt>`, which a wrapped cell carries as
         * well; the two clauses of its lock, which are independent, so a control may be
         * un-editable yet removable or editable yet not removable; whether it is a `w:group`,
         * which shuts its contents without a `w:lock` saying so and which the editor never writes
         * (`spec/notes/contentControls.md`); and `w:temporary` (§17.5.2.43) and `w:showingPlcHdr`
         * (§17.5.2.39), which `editor/plugins/controlLifecycle` acts on.
         * All of them are read off the prefix on import, which saves parsing that string again on
         * every draw.
         */
        ...controlAttrSpecs(OWN_CONTROL_ATTRS),
      },
      toDOM(mark) {
        const control = controlFactsOf(OWN_CONTROL_ATTRS, mark.attrs);
        return [
          "span",
          {
            class: controlClassName(
              control,
              editorClassNames.sdt,
              editorClassNames.sdtLocked
            ),
            "data-key": numberText(mark.attrs.key),
            "data-depth": numberText(mark.attrs.depth),
            ...controlToDom(control),
          },
          0,
        ];
      },
      parseDOM: [
        {
          tag: `span.${editorClassNames.sdt}`,
          getAttrs: (dom) => {
            const prefix = rawXml(dom, PREFIX_DOM_ATTR, SDT_PREFIX);
            // With no opening tag to put back there is no control left to write out
            if (prefix === null || prefix === false) return false;
            return {
              key: parseInt10(dom.getAttribute("data-key"), 0),
              depth: parseInt10(dom.getAttribute("data-depth"), 0),
              ...controlAttrsFromDom(OWN_CONTROL_ATTRS, dom, prefix),
            };
          },
        },
      ],
    },
    /**
     * The hyperlink (`w:hyperlink`) a stretch of inline content sits inside.
     *
     * It stands between the control and the run for the same reason the control stands outside
     * both: a link wraps whole runs in the file, and a link inside a content control has to come
     * back out inside it (`docx/serializeParagraph`).
     */
    link: {
      group: WRAPPER_GROUP,
      // A character typed against either edge of a link belongs outside it, and that is also what
      // decides whether a caret counts as standing in one (`editor/commands/linkCommands`)
      inclusive: false,
      attrs: {
        ...WRAPPER_ATTRS,
        /**
         * The opening XML of the `<w:hyperlink>`, which carries everything about the link we never
         * read: `w:tooltip`, `w:history`, `w:docLocation`, `w:anchor`. null for a link made in the
         * editor, which the export writes an opening tag for.
         */
        linkPrefix: { default: null },
        /**
         * The address, read through the relationship the wrapper names. null for a link that names
         * a bookmark alone, or one whose relationship leads nowhere we can follow: the wrapper still
         * travels, and no address is offered for it.
         */
        href: { default: null },
      },
      toDOM(mark) {
        return [
          "span",
          {
            class: editorClassNames.link,
            // The address is drawn as data rather than as an `href`, so that nothing on the page
            // navigates: a click in the text places the caret, and opening the address is offered
            // by the link panel instead
            "data-href": text(mark.attrs.href),
            "data-link-prefix": text(mark.attrs.linkPrefix),
            "data-key": numberText(mark.attrs.key),
            "data-depth": numberText(mark.attrs.depth),
          },
          0,
        ];
      },
      parseDOM: [
        {
          tag: `span.${editorClassNames.link}`,
          getAttrs: (dom) => {
            const prefix = rawXml(dom, "data-link-prefix", LINK_PREFIX);
            const href = dom.getAttribute("data-href");
            if (prefix === false) return false;
            // With neither an opening tag to put back nor an address to write one from, there is
            // no link left to write out
            if (prefix === null && href === null) return false;
            return {
              linkPrefix: prefix,
              href,
              key: parseInt10(dom.getAttribute("data-key"), 0),
              depth: parseInt10(dom.getAttribute("data-depth"), 0),
            };
          },
        },
      ],
    },
    /**
     * The run mark carries the original XML untouched, so even formatting we cannot
     * interpret survives editing unchanged.
     */
    run: {
      attrs: {
        rPr: { default: null },
        rAttrs: { default: null },
        /** Derived run formatting; see `./attrRoles`. */
        format: { default: null },
      },
      toDOM(mark) {
        return runMarkSpec(mark.attrs, DEFAULT_FONT_FALLBACKS);
      },
      parseDOM: [
        {
          tag: `span.${editorClassNames.run}`,
          getAttrs: (dom) => {
            const rAttrs = rawXml(dom, "data-rattrs", ATTRIBUTES);
            const rPr = rawXml(dom, "data-rpr", ELEMENT("rPr"));
            if (rAttrs === false || rPr === false) return false;
            return {
              rAttrs,
              rPr,
              format: toRunFormat(parseJson(dom.getAttribute("data-fmt"))),
            };
          },
        },
      ],
    },
    /** A text tab whose mark retains the attributes of the source `w:tab`. */
    tab: {
      inclusive: false,
      attrs: { tabAttrs: { default: null } },
      toDOM(mark) {
        return [
          "span",
          {
            class: editorClassNames.tab,
            "data-tattrs": text(mark.attrs.tabAttrs),
          },
          0,
        ];
      },
      parseDOM: [
        {
          tag: `span.${editorClassNames.tab}`,
          getAttrs: (dom) => {
            const tabAttrs = rawXml(dom, "data-tattrs", ATTRIBUTES);
            return tabAttrs === false ? false : { tabAttrs };
          },
        },
      ],
    },
  },
});
