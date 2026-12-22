import { type TableWidth, widthNumber } from "../model/format";
import { elementXml, type XmlAttr } from "../ooxml/element";
import { DocxExportError } from "../ooxml/errors";
import { wName } from "../ooxml/names";
import {
  innerXml,
  type Props,
  parseProps,
  propsChild,
  setChild,
} from "../ooxml/props";
import { ST_MeasurementOrPercent } from "../ooxml/simpleTypes";

/** Splits the original formatting fragment up by child. With no fragment, we start from an empty one */
export function propsOf(xml: unknown, tag: string): Props {
  if (typeof xml !== "string") return { tag, attrs: null, children: [] };
  const parsed = parseProps(xml);
  // We stop rather than quietly throwing away formatting we could not make out
  if (!parsed) {
    throw new DocxExportError("malformed-xml", `${tag} cannot be rewritten`);
  }
  return parsed;
}

/**
 * An element whose attributes the model decides, keeping whatever stood inside the one it replaces.
 *
 * These elements carry attributes alone in the schema, so what a producer put inside is nothing
 * this package models. It is still content the file arrived with, and a rebuilt block that quietly
 * dropped it would be a block the verifier (`./storyProjection`) cannot see all of.
 */
export function modelled(
  name: string,
  attrs: readonly XmlAttr[],
  replacing: string | undefined
): string {
  const inner = replacing === undefined ? "" : innerXml(replacing);
  return elementXml(wName(name), attrs, inner === "" ? [] : [inner]);
}

/**
 * The number a width goes out as.
 *
 * A width that carries no number, and one no whole count can record, both go out with the 0 Word
 * writes in its place. Word counts a `dxa` width in whole twips and a `pct` one in whole fiftieths,
 * so a number that arrived with a fraction is rounded rather than written down as it stands.
 */
function widthText(width: TableWidth): string {
  const value = widthNumber(width);
  if (value === null || !Number.isFinite(value)) return "0";
  return (
    ST_MeasurementOrPercent.format({
      kind: "number",
      value: Math.round(value),
    }) ?? "0"
  );
}

function widthXml(
  name: string,
  width: TableWidth,
  replacing: string | undefined
): string {
  return modelled(
    name,
    [
      [wName("w"), widthText(width)],
      [wName("type"), width.type],
    ],
    replacing
  );
}

/**
 * Rewrites the child that records the width with the value the model holds.
 *
 * If the model holds no width (that is, a width we failed to read), the original is left untouched.
 * That way a width whose meaning we do not know survives editing unchanged.
 */
export function withWidth(
  props: Props,
  name: "tblW" | "tcW",
  width: TableWidth | null
): Props {
  if (!width) return props;
  const replacing = propsChild(props.children, name)?.xml;
  return setChild(props, name, widthXml(name, width, replacing));
}

/** The `w:gridSpan` these properties state for a cell this wide, and null for one column, which needs none */
export function gridSpanXml(props: Props, colspan: number): string | null {
  return colspan > 1
    ? modelled(
        "gridSpan",
        [[wName("val"), `${colspan}`]],
        propsChild(props.children, "gridSpan")?.xml
      )
    : null;
}
