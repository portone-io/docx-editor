import { DocxImportError } from "./errors";
import {
  isKnownPrefix,
  NAMESPACES,
  R_NS,
  W_NS,
  W_PREFIX,
  XMLNS,
  xmlnsName,
} from "./names";

export { R_NS, W_NS };

/**
 * The prefixes whose meaning the editor depends on, and the namespace each one has to carry.
 *
 * Every element the writer spells out is a `w:` one, and the relationship a link or an image points
 * at is named by `r:id` or `r:embed`, so a fragment that bound either prefix elsewhere would leave
 * the writer's own markup meaning something else.
 */
export const RESERVED_PREFIXES: ReadonlyMap<string, string> = new Map([
  ["w", W_NS],
  ["r", R_NS],
]);

/** The name with its namespace prefix stripped off (`w:ascii` -> `ascii`) */
export function localPart(name: string): string {
  const colon = name.indexOf(":");
  return colon === -1 ? name : name.slice(colon + 1);
}

/**
 * The control characters XML 1.0 cannot carry.
 * If even one of them makes it inside, Word will fail to open the file.
 */
// biome-ignore lint/suspicious/noControlCharactersInRegex: stripping this very list is what this rule is for
const FORBIDDEN = /[\u0000-\u0008\u000B\u000C\u000E-\u001F]/;
const ALL_FORBIDDEN = new RegExp(FORBIDDEN, "g");

/**
 * Makes a value safe to drop verbatim into either text content or an attribute value.
 *
 * Attribute values are wrapped in double quotes everywhere we write them, so single quotes are left alone.
 * Control characters that cannot be carried are stripped. Incoming text is already filtered by
 * `editor/plainText`, but this is the last net that keeps an unopenable file from going out
 * no matter which path the text came in through.
 */
export function escapeXml(value: string): string {
  const escaped = value
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
  return FORBIDDEN.test(escaped) ? escaped.replace(ALL_FORBIDDEN, "") : escaped;
}

function hasBom(bytes: Uint8Array): boolean {
  return (
    bytes.length >= 3 &&
    bytes[0] === 0xef &&
    bytes[1] === 0xbb &&
    bytes[2] === 0xbf
  );
}

export function decodeUtf8(bytes: Uint8Array): {
  text: string;
  hadBom: boolean;
} {
  return {
    text: new TextDecoder("utf-8").decode(bytes),
    hadBom: hasBom(bytes),
  };
}

/**
 * The same, and null for bytes no UTF-8 decoder reads: a byte it cannot read decodes to U+FFFD,
 * and writing that text back would put the replacement character in the file in its place.
 */
export function decodeUtf8Strictly(
  bytes: Uint8Array
): { text: string; hadBom: boolean } | null {
  try {
    const text = new TextDecoder("utf-8", { fatal: true }).decode(bytes);
    return { text, hadBom: hasBom(bytes) };
  } catch {
    return null;
  }
}

export function encodeUtf8(text: string, withBom: boolean): Uint8Array {
  return new TextEncoder().encode(withBom ? "\u{FEFF}" + text : text);
}

/**
 * Whether the source declares a DTD. Only the prolog is scanned, walking construct by construct so
 * a comment or processing instruction carrying a `<` (e.g. `<!-- < -->`) cannot end the scan early
 * and hide a following doctype, and a `<!DOCTYPE` in text or CDATA is not mistaken for one.
 */
function declaresDtd(source: string): boolean {
  const DOCTYPE = "<!DOCTYPE";
  let at = 0;
  for (;;) {
    const opens = source.indexOf("<", at);
    if (opens === -1) return false;
    const opening = source.slice(opens, opens + DOCTYPE.length);
    if (opening.toUpperCase() === DOCTYPE) return true;
    // Anything that is neither a comment nor a processing instruction is the root element
    const closes = opening.startsWith("<!--")
      ? source.indexOf("-->", opens + 4)
      : opening.startsWith("<?")
        ? source.indexOf("?>", opens + 2)
        : -1;
    // An unterminated one is markup the parser refuses anyway, so nothing is left to read
    if (closes === -1) return false;
    at = closes;
  }
}

/**
 * What reading a package part asks of a runtime: an XML string in, a document out.
 *
 * A browser's `DOMParser` is one, and so is a `DOMParser` from jsdom. The package ships none of
 * them.
 *
 * Markup it cannot read may be answered either way a parser answers one: by handing back a
 * document holding a `parsererror` element, or by throwing. Both are read as `malformed-xml`.
 */
export interface XmlParser {
  parseFromString(source: string, type: "application/xml"): Document;
}

let scopedParser: XmlParser | undefined;

/** The parser named here, else the one the enclosing scope settled on, else the browser's own */
function resolveParser(parser: XmlParser | undefined): XmlParser {
  const named = parser ?? scopedParser;
  if (named) return named;
  if (typeof DOMParser === "function") return new DOMParser();
  throw new DocxImportError(
    "no-xml-parser",
    "no XML parser: pass `xmlParser` or install a DOMParser global"
  );
}

/**
 * Runs `work` with every `parseXml` inside it reading through the one parser settled on here.
 *
 * Settling it at the boundary rather than at each read is what lets an entry point turn a runtime
 * holding no parser down before it has read anything, instead of wherever the first part happens
 * to be parsed; it also means one parser serves the whole call rather than a fresh `DOMParser`
 * being built for every part.
 *
 * The public entry points are synchronous, so the scope covers exactly the work one of them does
 * and nothing that runs after it. `undefined` keeps the enclosing scope's parser rather than
 * clearing it, which is what lets an entry point opening a file through another one - the verifier
 * running two imports - hand its own parser down without every inner call having to carry it.
 */
export function withXmlParser<T>(
  parser: XmlParser | undefined,
  work: () => T
): T {
  const enclosing = scopedParser;
  scopedParser = resolveParser(parser);
  try {
    return work();
  } finally {
    scopedParser = enclosing;
  }
}

export function parseXml(source: string): Document {
  // ECMA-376 allows no DTD in a package part, and an XML parser expands the entities one
  // declares, so a part carrying one could show text that the part itself does not hold
  if (declaresDtd(source)) {
    throw new DocxImportError("malformed-xml", "the XML declares a DTD");
  }
  let doc: Document;
  try {
    doc = resolveParser(undefined).parseFromString(source, "application/xml");
  } catch (cause) {
    // A parser is free to answer markup it cannot read by throwing rather than by handing back a
    // document holding a `parsererror`, and either way the source did not parse. This package's
    // own refusals keep the code they were raised with
    if (cause instanceof DocxImportError) throw cause;
    throw new DocxImportError("malformed-xml", "could not parse the XML", {
      cause,
    });
  }
  if (doc.getElementsByTagName("parsererror").length > 0) {
    throw new DocxImportError("malformed-xml", "could not parse the XML");
  }
  return doc;
}

/**
 * Gathers the namespace prefixes used in the fragment and declares them.
 *
 * A prefix `NAMESPACES` knows is bound to the namespace it stands for, so an attribute read off
 * the fragment by namespace answers what it would in the part the fragment came out of. A prefix
 * it does not know is bound to a placeholder, which carries no meaning but keeps the parser going:
 * a fragment naming `o:`, `v:` or `wne:` would otherwise fail to parse and be refused whole
 * (`ooxml/fragment`), taking the node that held it with it.
 *
 * An attribute standing at the very start of the string counts too, since a fragment may be an
 * attribute list of its own (`attrString`) rather than an element.
 */
export function namespaceDecls(xml: string): string {
  const prefixes = new Set<string>([W_PREFIX]);
  for (const [, prefix] of xml.matchAll(/<\/?([A-Za-z_][\w.-]*):/g)) {
    prefixes.add(prefix);
  }
  for (const [, prefix] of xml.matchAll(
    /(?:^|[\s"'])([A-Za-z_][\w.-]*):[\w.-]+=/g
  )) {
    prefixes.add(prefix);
  }
  // `xml` and `xmlns` are names that cannot be redeclared. Declaring them makes parsing fail
  prefixes.delete("xml");
  prefixes.delete(XMLNS);
  return Array.from(prefixes)
    .map((prefix) => {
      const namespace = isKnownPrefix(prefix)
        ? NAMESPACES[prefix]
        : `urn:docx-editor:${prefix}`;
      return `${xmlnsName(prefix)}="${namespace}"`;
    })
    .join(" ");
}

export function elementChildren(el: Element): Element[] {
  return Array.from(el.children);
}

/**
 * The value of the attribute with this local name, whatever prefix it was written under.
 *
 * A document is free to bind the WordprocessingML namespace to a prefix of its own, so an
 * attribute is looked up by the name it carries rather than by the spelling a producer chose.
 */
export function attributeByLocalName(
  el: Element,
  localName: string
): string | null {
  return (
    Array.from(el.attributes).find((entry) => entry.localName === localName)
      ?.value ?? null
  );
}

export function childByLocalName(el: Element, name: string): Element | null {
  return elementChildren(el).find((child) => child.localName === name) ?? null;
}

/** Turns an opening tag's attributes into an `a="b" c="d"` string */
export function attrString(el: Element): string | null {
  if (el.attributes.length === 0) return null;
  return Array.from(el.attributes)
    .map((attr) => `${attr.name}="${escapeXml(attr.value)}"`)
    .join(" ");
}

/**
 * The `nodeType` values read below, written as the numbers the DOM standard fixes them to.
 *
 * `Node` and `Element` are names in the type positions here and nowhere else. Reading a constant
 * off the `Node` global would make the package ask a runtime for an object it has no other use for.
 */
const ELEMENT_NODE = 1;
const TEXT_NODE = 3;
const CDATA_SECTION_NODE = 4;
const PROCESSING_INSTRUCTION_NODE = 7;
const COMMENT_NODE = 8;

/** What to do with a processing instruction met on the way */
type Instructions = "refuse" | "keep";

/** Whether this node is an element */
export function isElement(node: Node): node is Element {
  return node.nodeType === ELEMENT_NODE;
}

function serializeChildNode(node: Node, instructions: Instructions): string {
  if (isElement(node)) return serializeNode(node, instructions);
  if (node.nodeType === TEXT_NODE || node.nodeType === CDATA_SECTION_NODE) {
    return escapeXml(node.nodeValue ?? "");
  }
  if (node.nodeType === COMMENT_NODE) {
    return `<!--${node.nodeValue ?? ""}-->`;
  }
  if (
    node.nodeType === PROCESSING_INSTRUCTION_NODE &&
    instructions === "keep"
  ) {
    return `<?${node.nodeName} ${node.nodeValue ?? ""}?>`;
  }
  throw new DocxImportError(
    "unsupported-content",
    "the document holds an XML node we cannot write back out"
  );
}

function serializeNode(el: Element, instructions: Instructions): string {
  const attrs = attrString(el);
  const open = attrs ? `<${el.nodeName} ${attrs}` : `<${el.nodeName}`;
  const inner = Array.from(el.childNodes)
    .map((child) => serializeChildNode(child, instructions))
    .join("");
  return inner ? `${open}>${inner}</${el.nodeName}>` : `${open}/>`;
}

/**
 * Turns a single element back into an XML string.
 *
 * The browser's XMLSerializer adds fresh declarations such as `xmlns:w` to a fragment it cut out.
 * That declaration already sits at the very top of the document, so we write the string ourselves
 * to keep markup that was not in the original from creeping in.
 */
export function serializeXml(el: Element): string {
  return serializeNode(el, "refuse");
}

/** The same for an element the editor carries without drawing, its processing instructions kept */
export function serializeCarriedXml(el: Element): string {
  return serializeNode(el, "keep");
}
