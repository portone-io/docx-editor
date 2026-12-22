/**
 * The side stories a part beside the body is written from, told apart by what an edit did to each.
 *
 * Whether a story has to be written again is one question every story writer asks, so it is asked
 * here once. A writer answering it for itself would be free to keep a story another writer drops,
 * and the export invariants would have a third answer of their own.
 */

import type { Node as PMNode } from "prosemirror-model";
import { attrsText, openTagXml, type XmlAttr } from "../ooxml/element";
import type {
  DocxExportErrorCode,
  ExportPartName,
  ExportProblemReason,
} from "../ooxml/errors";
import { NAMESPACES, wName } from "../ooxml/names";
import {
  ensureRootDeclarations,
  partRootProblem,
  type RootDeclarations,
  splicePart,
} from "../ooxml/partSplice";
import { ST_DecimalNumber } from "../ooxml/simpleTypes";
import { parseAttrs, readTag, rootTagAt } from "../ooxml/tagScan";
import {
  attributeByLocalName,
  decodeUtf8,
  elementChildren,
  encodeUtf8,
  parseXml,
} from "../ooxml/xml";
import { sameSource } from "../schema/sourceEquality";
import {
  asStoryKey,
  STORY_KINDS,
  type StoryKey,
  type StoryKind,
  splitStoryKey,
  storiesOf,
  storyKey,
  storyNodeOf,
} from "../schema/stories";
import { type ExportRefs, NO_EXPORT_REFS } from "./exportRefs";
import { type StoryToSettle, withUniqueStoryIdentities } from "./identities";
import {
  availablePartPath,
  CONTENT_TYPES_PATH,
  readPart,
  relatedPartPath,
} from "./packageParts";
import type { PartPlanContext, PartPlanner } from "./partPlan";
import { directoryOf } from "./relationships";
import { scanBlocksIn } from "./scan";
import { type StoryContainer, serializeStory } from "./serializeStory";
import type { SessionStore } from "./session";
import type { ImportedStory } from "./story";

export type StoryChange =
  | { readonly change: "kept"; readonly imported: ImportedStory }
  | {
      readonly change: "edited";
      readonly imported: ImportedStory;
      readonly current: PMNode;
    }
  | { readonly change: "removed"; readonly imported: ImportedStory }
  | {
      readonly change: "added";
      readonly key: StoryKey;
      readonly current: PMNode;
    };

const DECIMAL = /^-?\d+$/;

/** Numbers in numeric order, which is the order an entry id is counted in; anything else by its text */
function byId(a: string, b: string): number {
  if (DECIMAL.test(a) && DECIMAL.test(b)) return Number(a) - Number(b);
  if (a === b) return 0;
  return a < b ? -1 : 1;
}

function arrivedChange(doc: PMNode, imported: ImportedStory): StoryChange {
  const current = storyNodeOf(doc, imported.key);
  if (current === null) return { change: "removed", imported };
  return sameSource(current, imported.doc)
    ? { change: "kept", imported }
    : { change: "edited", imported, current };
}

/** Every story of this kind the package arrived with or the document now holds, in part order then id order */
export function storyChangesOf(
  doc: PMNode,
  session: SessionStore,
  kind: StoryKind
): readonly StoryChange[] {
  const arrived = Array.from(session.stories.values())
    .filter((imported) => imported.kind === kind)
    .map((imported) => arrivedChange(doc, imported));
  const added = Object.keys(storiesOf(doc))
    .flatMap((text) => {
      const key = asStoryKey(text);
      return key === null ||
        !key.startsWith(`${kind}:`) ||
        session.stories.has(key)
        ? []
        : [key];
    })
    .sort((a, b) => byId(splitStoryKey(a).id, splitStoryKey(b).id))
    .flatMap((key): StoryChange[] => {
      const current = storyNodeOf(doc, key);
      return current === null ? [] : [{ change: "added", key, current }];
    });
  return [...arrived, ...added];
}

/** Whether any story of the kind changed, which is whether a part holding them is written at all */
function changed(changes: readonly StoryChange[]): boolean {
  return changes.some((change) => change.change !== "kept");
}

export type StoryChanged = Exclude<StoryChange["change"], "kept">;

export const EVERY_STORY_CHANGE: readonly StoryChanged[] = [
  "edited",
  "removed",
  "added",
];

const NO_FROZEN_ENTRIES: ReadonlySet<StoryKey> = new Set();

/**
 * What one part writer carries into the file: the kind of story it writes and the changes to one
 * it writes back. A change it leaves out has nowhere to go, and `docx/invariants` refuses it.
 */
export interface StoryWriting {
  readonly kind: StoryKind;
  readonly changes: readonly StoryChanged[];
  /** The stories it writes as the bytes they arrived as, whose change it therefore carries nowhere */
  frozenEntries(session: SessionStore): ReadonlySet<StoryKey>;
}

/** What a part holding one entry per story writes, which is every change to a story of its kind */
export function storyEntriesWriting(part: StoryEntriesPart): StoryWriting {
  return {
    kind: part.kind,
    changes: EVERY_STORY_CHANGE,
    frozenEntries: (session) => part.frozenEntries(session),
  };
}

/** A writer that takes these changes to every story of the kind, freezing none of them */
export function storyWriting(
  kind: StoryKind,
  changes: readonly StoryChanged[]
): StoryWriting {
  return { kind, changes, frozenEntries: () => NO_FROZEN_ENTRIES };
}

/** A change to a side story that no part writer carries into the file */
export interface UnwrittenStoryChange {
  readonly key: StoryKey;
  readonly change: StoryChanged;
}

/**
 * Every change the document made to a side story that no part writer carries into the file, as the
 * key it stands under and what was done to it.
 *
 * A story changes on the document node whether or not a writer carries it, so a kind with no
 * writer at all, a change a writer leaves out - a header story added or removed, which the header
 * writer does not write - and a change to an entry written as it arrived are all reported here
 * rather than dropped from the file without a word.
 */
export function unwrittenStoryChanges(
  writings: readonly StoryWriting[],
  doc: PMNode,
  session: SessionStore
): readonly UnwrittenStoryChange[] {
  const byKind = new Map(writings.map((writing) => [writing.kind, writing]));
  return STORY_KINDS.flatMap((kind) => {
    const writing = byKind.get(kind);
    const frozen = writing?.frozenEntries(session) ?? NO_FROZEN_ENTRIES;
    return storyChangesOf(doc, session, kind).flatMap((entry) => {
      if (entry.change === "kept") return [];
      const key = entry.change === "added" ? entry.key : entry.imported.key;
      const written =
        writing !== undefined &&
        writing.changes.includes(entry.change) &&
        !frozen.has(key);
      return written ? [] : [{ key, change: entry.change }];
    });
  });
}

/** One side story the export writes block by block, under the key it stands at */
export interface RewrittenStory {
  readonly key: StoryKey;
  readonly story: PMNode;
}

/**
 * Every side story the export writes block by block, which is every one a part writer carries an
 * addition or an edit of.
 *
 * A story the writer hands back as the bytes it arrived as - one nobody touched, one its part
 * freezes, one whose change no writer carries, which `unwrittenStoryChanges` refuses instead -
 * goes out holding exactly what it came in holding, so nothing about it can newly be refused. The
 * same "changed and written" answer decides both, so a writer and the invariants cannot disagree
 * about which story is written from a node.
 */
export function rewrittenStories(
  writings: readonly StoryWriting[],
  doc: PMNode,
  session: SessionStore
): readonly RewrittenStory[] {
  const byKind = new Map(writings.map((writing) => [writing.kind, writing]));
  return STORY_KINDS.flatMap((kind) => {
    const writing = byKind.get(kind);
    if (writing === undefined) return [];
    const frozen = writing.frozenEntries(session);
    return storyChangesOf(doc, session, kind).flatMap(
      (entry): RewrittenStory[] => {
        if (entry.change !== "added" && entry.change !== "edited") return [];
        const key = entry.change === "added" ? entry.key : entry.imported.key;
        return writing.changes.includes(entry.change) && !frozen.has(key)
          ? [{ key, story: entry.current }]
          : [];
      }
    );
  });
}

/** A part holding one entry per story, e.g. `w:footnotes` holding a `w:footnote` apiece */
export interface StoryEntriesPart {
  readonly name: ExportPartName;
  readonly kind: StoryKind;
  readonly relType: string;
  readonly contentType: string;
  /** The file name a part this planner creates takes beside the main part, ahead of any number */
  readonly stem: string;
  /** The local name of the part's root element */
  readonly root: string;
  /** The local name of the element each story stands in */
  readonly entry: string;
  /** The ids the document's references to this part name, which a part this planner creates keeps clear of */
  referencedIds(doc: PMNode): ReadonlySet<string>;
  /**
   * The stories this part writes as the bytes they arrived as, whatever the document now says of
   * them, and none for a part that writes every story it holds. `docx/invariants` refuses a change
   * to one before anything is written.
   */
  frozenEntries(session: SessionStore): ReadonlySet<StoryKey>;
  /** The entries a part this planner creates opens with, before any story */
  prelude(taken: ReadonlySet<string>): string;
}

/** One story a part writes, beside the key it stands under */
export interface StoryEntry extends StoryToSettle {
  readonly key: StoryKey;
}

interface WrittenStory extends StoryEntry {
  readonly change: StoryChange;
}

/** The story an entry goes out as, and null for one the part leaves out */
function writtenStoryOf(
  change: StoryChange,
  frozen: ReadonlySet<StoryKey>
): PMNode | null {
  if (change.change === "added") return change.current;
  if (change.change === "kept" || frozen.has(change.imported.key)) {
    return change.imported.doc;
  }
  return change.change === "edited" ? change.current : null;
}

function writtenStories(
  changes: readonly StoryChange[],
  frozen: ReadonlySet<StoryKey>
): readonly WrittenStory[] {
  return changes.flatMap((change): WrittenStory[] => {
    const story = writtenStoryOf(change, frozen);
    if (story === null) return [];
    const key = change.change === "added" ? change.key : change.imported.key;
    return [
      {
        change,
        key,
        story,
        frozen: change.change !== "added" && frozen.has(key),
      },
    ];
  });
}

/**
 * The stories a part is written with, in the order it writes them, and none where no story of its
 * kind changed and the part is not written at all. The identity pass runs over this list as one
 * part, and the export invariants ask the same list.
 */
export function storyEntriesOf(
  part: StoryEntriesPart,
  doc: PMNode,
  session: SessionStore
): readonly StoryEntry[] {
  const changes = storyChangesOf(doc, session, part.kind);
  return changed(changes)
    ? writtenStories(changes, part.frozenEntries(session))
    : [];
}

/** One reason the part cannot take the changes its stories went through */
export interface StoryPartProblem {
  readonly code: DocxExportErrorCode;
  readonly message: string;
  readonly reason: ExportProblemReason;
}

/**
 * The stories added under a key naming no whole number.
 *
 * An added entry is written under the id its key names, and an entry identifies itself by an
 * `ST_DecimalNumber` (§17.11.2, §17.11.8), so a key such as `footnote:abc` would write a file no
 * reader takes. The ids the package arrived with are the part's own and are written back as they
 * came, whatever they spell.
 */
function addedIdProblems(
  part: StoryEntriesPart,
  changes: readonly StoryChange[]
): readonly StoryPartProblem[] {
  return changes.flatMap((change): StoryPartProblem[] => {
    if (change.change !== "added") return [];
    const story = splitStoryKey(change.key);
    return ST_DecimalNumber.parse(story.id) === null
      ? [
          {
            code: "unsupported-content",
            message: `the ${change.key} story is named by no whole number, and a ${wName(part.entry)} is identified by one`,
            reason: { kind: "story-id-not-a-number", story },
          },
        ]
      : [];
  });
}

/**
 * Why the part cannot take what the document did to its stories, or none when it can. The part the
 * package holds is rewritten around its root element, and a part the package lacks is declared in
 * the content types part, which the export does not write from nothing.
 */
export function storyEntriesProblems(
  part: StoryEntriesPart,
  doc: PMNode,
  session: SessionStore
): readonly StoryPartProblem[] {
  const changes = storyChangesOf(doc, session, part.kind);
  if (!changed(changes)) return [];
  const added = addedIdProblems(part, changes);
  if (added.length > 0) return added;
  const xml = readPart(
    session.parts,
    relatedPartPath(session.parts, session.mainPartPath, part.relType)
  );
  if (xml !== null) {
    const problem = partRootProblem(xml, part.root);
    return problem === null
      ? []
      : [
          {
            code: "malformed-xml",
            message: problem,
            reason: { kind: "unwritable-part-root", part: part.name },
          },
        ];
  }
  return session.parts.has(CONTENT_TYPES_PATH)
    ? []
    : [
        {
          code: "missing-content-types",
          message: `cannot add a part to a package that has no ${CONTENT_TYPES_PATH}`,
          reason: { kind: "missing-content-types", part: part.name },
        },
      ];
}

/** What a rewritten or created part declares: every entry this writer puts out is spelled under `w` */
export const ENTRY_MARKUP: RootDeclarations = {
  namespaces: { w: NAMESPACES.w },
};

const XML_DECLARATION =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

function containerOf(part: StoryEntriesPart, id: string): StoryContainer {
  const name = wName(part.entry);
  return {
    open: openTagXml(name, attrsText([[wName("id"), id]])),
    close: `</${name}>`,
  };
}

/** One entry as the part writes it: an untouched one as the bytes it arrived as, an edited one block by block */
function entryXml(
  part: StoryEntriesPart,
  { change, frozen }: WrittenStory,
  settled: PMNode,
  refs: ExportRefs
): string {
  if (change.change === "added") {
    return serializeStory(
      settled,
      null,
      containerOf(part, splitStoryKey(change.key).id),
      refs
    );
  }
  const { imported } = change;
  return frozen || settled === imported.doc
    ? imported.xml
    : serializeStory(settled, imported, imported, refs);
}

/** What stands between the last entry and the root's closing tag, which is the layout a producer left there */
function beforeClosingTag(suffix: string): string {
  let at = suffix.indexOf("<");
  while (at !== -1) {
    const tag = readTag(suffix, at);
    if (tag === null || tag.kind === "close") return suffix.slice(0, at);
    at = suffix.indexOf("<", tag.end);
  }
  return suffix;
}

/**
 * The part with its entries in the order it holds them, then every story added since.
 *
 * What stands in the root and is no story - an entry naming no id, anything else a producer put
 * there - goes back out as it arrived, and the second entry naming an id already written is left
 * out, since every reader takes the first (`docx/story`).
 */
function rewrittenPart(
  part: StoryEntriesPart,
  xml: string,
  arrived: ReadonlyMap<StoryKey, string>,
  appended: string
): string {
  const scan = scanBlocksIn(xml, (_tag, depth) => depth === 0);
  const seen = new Set<string>();
  const entries = elementChildren(parseXml(xml).documentElement).map(
    (el, at) => {
      const slice = scan?.blocks[at]?.xml ?? "";
      const id =
        el.localName === part.entry ? attributeByLocalName(el, "id") : null;
      if (id === null) return slice;
      if (seen.has(id)) return "";
      seen.add(id);
      const entry = arrived.get(storyKey(part.kind, id));
      return entry === undefined
        ? ""
        : slice.slice(0, slice.indexOf("<")) + entry;
    }
  );
  return ensureRootDeclarations(
    splicePart(xml, {
      root: part.root,
      replaceChildren:
        entries.join("") + appended + beforeClosingTag(scan?.suffix ?? ""),
    }),
    ENTRY_MARKUP
  );
}

/**
 * The namespaces the main part's root binds, and what it lets a reader ignore.
 *
 * A block moved out of the body keeps the markup it was written in there - a `w14:paraId`, a `w15`
 * property - so a part this writer creates binds every prefix the way the body does, which is also
 * how Word writes every part of a package.
 */
function mainDeclarations(documentPrefix: string): readonly XmlAttr[] {
  const at = rootTagAt(documentPrefix);
  const tag = at === -1 ? null : readTag(documentPrefix, at);
  if (tag === null || tag.kind !== "open") return [];
  const attrs = parseAttrs(documentPrefix.slice(tag.nameEnd, tag.end - 1));
  return (attrs ?? []).filter(
    ([name]) =>
      (name.startsWith("xmlns:") && name !== "xmlns:w") ||
      name === "mc:Ignorable"
  );
}

function createdPart(
  part: StoryEntriesPart,
  session: SessionStore,
  children: string
): string {
  const name = wName(part.root);
  const declarations = attrsText(mainDeclarations(session.documentPrefix));
  return ensureRootDeclarations(
    `${XML_DECLARATION}${openTagXml(name, declarations === "" ? null : declarations)}${children}</${name}>`,
    ENTRY_MARKUP
  );
}

function planEntries(
  part: StoryEntriesPart,
  doc: PMNode,
  session: SessionStore,
  context: PartPlanContext
): ReadonlyMap<string, Uint8Array> | null {
  const changes = storyChangesOf(doc, session, part.kind);
  if (!changed(changes)) return null;
  const refs: ExportRefs = {
    ...NO_EXPORT_REFS,
    notes: context.notes,
    session,
  };
  const written = writtenStories(changes, part.frozenEntries(session));
  const arrived = Array.from(session.stories.values())
    .filter(({ kind }) => kind === part.kind)
    .flatMap(({ blocks }) => blocks);
  const settled = withUniqueStoryIdentities(written, arrived);
  const entries = written.map((entry, at) => ({
    change: entry.change,
    xml: entryXml(part, entry, settled[at] ?? entry.story, refs),
  }));
  const appended = entries
    .flatMap(({ change, xml }) => (change.change === "added" ? [xml] : []))
    .join("");
  const related = relatedPartPath(
    session.parts,
    session.mainPartPath,
    part.relType
  );
  const path =
    related ??
    availablePartPath(session.parts, session.mainPartPath, part.stem);
  const bytes = session.parts.get(path);
  if (bytes !== undefined) {
    const { text, hadBom } = decodeUtf8(bytes);
    const arrived = new Map(
      entries.flatMap(({ change, xml }): [StoryKey, string][] =>
        change.change === "added" ? [] : [[change.imported.key, xml]]
      )
    );
    return new Map([
      [path, encodeUtf8(rewrittenPart(part, text, arrived, appended), hadBom)],
    ]);
  }
  if (related === null) {
    context.relationships.add({
      type: part.relType,
      target: path.slice(directoryOf(session.mainPartPath).length),
    });
  }
  context.contentTypes.addOverride(path, part.contentType);
  const taken = new Set([
    ...changes.map((change) =>
      change.change === "added"
        ? splitStoryKey(change.key).id
        : change.imported.id
    ),
    ...part.referencedIds(doc),
  ]);
  return new Map([
    [
      path,
      encodeUtf8(
        createdPart(part, session, part.prelude(taken) + appended),
        false
      ),
    ],
  ]);
}

/**
 * A planner for a part holding one entry per story.
 *
 * Nothing is written while every story of the kind stands as it arrived, so an untouched package
 * hands the part back as its own bytes. Once one changed, the part is written in the order it holds
 * its entries: an untouched entry as it arrived, an edited one again, a removed one not at all,
 * and every story added since after them in id order. A package holding no such part gets one,
 * with its relationship, its content type, and the entries `prelude` opens it with.
 */
export function storyEntriesPlanner(part: StoryEntriesPart): PartPlanner {
  return {
    name: part.name,
    plan: (doc, session, context) => planEntries(part, doc, session, context),
  };
}
