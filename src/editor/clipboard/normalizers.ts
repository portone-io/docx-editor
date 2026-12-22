/**
 * What a slice has to obey before it may be put into this document.
 *
 * A slice reaching a paste says where its blocks came from, which list its paragraphs belong to,
 * which comment its markers open, and what everything is drawn with. None of those mean anything
 * outside the document that wrote them: a block naming a fragment of the file would be written
 * from that fragment a second time, a list number naming no definition here would be exported
 * bare, and a comment marker copied along would open a range the comment part never opens. So a
 * paste is a normalization rather than an insertion, and each rule stands as one normalizer over
 * the whole slice, in the order they are declared.
 *
 * A move drop is the exception the first two rules read: content dragged from one place in this
 * very document to another is the same content, so it keeps the identity it had and the anchors it
 * stood in. The source of a move is deleted along with the drop, so nothing is duplicated.
 */

import {
  type Attrs,
  Fragment,
  Mark,
  type Node as PMNode,
  Slice,
} from "prosemirror-model";
import type { EditorState } from "prosemirror-state";
import { CellSelection, isInTable } from "prosemirror-tables";
import {
  paragraphAttrsOf,
  resolveParagraph,
  resolveRun,
} from "../../docx/formatting";
import {
  copiedNoteStory,
  nextNoteId,
  takenNoteIds,
} from "../../docx/notes/newNote";
import { withListNumbering } from "../../docx/paraProps";
import type { NewLists } from "../../numbering/listRegistry";
import {
  allocateList,
  type ListKind,
  templateList,
} from "../../numbering/listTemplate";
import type { NewList } from "../../numbering/parseNumbering";
import {
  COMMENT_RANGE_MARKERS,
  PERMISSION_MARKERS,
  RANGE_MARKERS,
} from "../../ooxml/rangeMarkers";
import { docxSchema } from "../../schema";
import { withoutContinuedCells } from "../../schema/continuedCells";
import { leftOnControls } from "../../schema/keptControls";
import { shownIn } from "../../schema/keptMarkers";
import {
  guardedEntries,
  isRangeMarker,
  wholeBookmarks,
  withoutCarriedMarkers,
} from "../../schema/preservedFragments";
import {
  EDITABLE_NOTE_KINDS,
  type NoteKey,
  type NoteKind,
  storiesOf,
  storyKey,
} from "../../schema/stories";
import { listRefOf, numIdsIn } from "../commands/listCommands";
import { documentFormatting } from "../documentStyles";
import { documentOf } from "../editorDocument";
import {
  canStartNewList,
  documentNumbering,
} from "../plugins/numberingDecorations";
import type { PastedContent } from "./htmlReader";
import {
  type ListKinds,
  NO_LIST_KINDS,
  NO_NOTE_STORIES,
  type NoteStories,
} from "./internalChannel";

/** What one normalizer answers about the document the slice is going into */
export interface NormalizeContext {
  readonly state: EditorState;
  /** A drop that moves what it carries rather than copying it, which keeps its source identity */
  readonly move: boolean;
  /**
   * The list numbers this document answers for: the ones it defines, the ones a list started
   * while editing was registered under, the ones its paragraphs wear, and the ones this very
   * paste has started.
   */
  readonly knownLists: ReadonlySet<number>;
  /**
   * What the numbers the slice names meant where it was copied, for the numbers this document
   * cannot answer for. Empty for a slice that came in as markup, whose lists were given numbers
   * of this document as they were read.
   */
  readonly listKinds: ListKinds;
  /**
   * A number for a list this slice starts, registered with the definition it is started with, as
   * the list button starts one. Null in a document with nowhere to write a definition.
   */
  startList(kind: ListKind): number | null;
  /**
   * What the notes the slice's references call said where it was copied
   * (`./internalChannel`). Empty for a slice that arrived any other way, whose references name
   * notes of a document this one knows nothing about.
   */
  readonly noteStories: NoteStories;
  /**
   * A note this paste puts in, under an id no note of this document answers to, registered in
   * `PastedContent.newStories`. It answers with the id the reference is pasted under.
   */
  startNote(kind: NoteKind, story: PMNode): string;
}

export type SliceNormalizer = (
  slice: Slice,
  context: NormalizeContext
) => Slice;

function xmlAttr(value: unknown): string | null {
  return typeof value === "string" ? value : null;
}

function withAttrs(node: PMNode, attrs: Attrs): PMNode {
  return node.type.create(attrs, node.content, node.marks);
}

/**
 * The children of one fragment rewritten, with the ones the mapping takes out left out.
 *
 * `openStart` and `openEnd` here are the depths this fragment is still open to. A node the mapping
 * takes out from under one of them carries the open path, so an empty paragraph stands in its
 * place: how a paste joins the text around it is not this mapping's to decide.
 */
function mapFragment(
  fragment: Fragment,
  openStart: number,
  openEnd: number,
  f: (node: PMNode) => PMNode | null
): Fragment {
  const mapped: PMNode[] = [];
  fragment.forEach((child, _offset, index) => {
    const first = index === 0;
    const last = index === fragment.childCount - 1;
    const inside = child.isText
      ? child
      : child.type.create(
          child.attrs,
          mapFragment(
            child.content,
            first ? openStart - 1 : 0,
            last ? openEnd - 1 : 0,
            f
          ),
          child.marks
        );
    const next = f(inside);
    if (next !== null) mapped.push(next);
    else if ((first && openStart > 0) || (last && openEnd > 0)) {
      mapped.push(docxSchema.nodes.paragraph.create());
    }
  });
  return Fragment.fromArray(mapped);
}

/** The slice with every node rewritten depth first, and the ones mapped to null taken out */
export function mapSliceNodes(
  slice: Slice,
  f: (node: PMNode) => PMNode | null
): Slice {
  return new Slice(
    mapFragment(slice.content, slice.openStart, slice.openEnd, f),
    slice.openStart,
    slice.openEnd
  );
}

/**
 * Takes the source identity off what is pasted.
 *
 * A block names the fragment of the opened file it came from, and the export writes that fragment
 * back verbatim rather than building one. Two blocks naming the same fragment would therefore go
 * out as the same bytes twice, identifiers and all, so a pasted copy names none and is written
 * from the model instead. A preserved block holding its own XML is that XML wherever it stands and
 * travels whole; one that only names a fragment has nothing of its own to travel with, so it goes.
 */
export const dropSourceIdentity: SliceNormalizer = (slice, { move }) =>
  move
    ? slice
    : mapSliceNodes(slice, (node) => {
        if (node.type === docxSchema.nodes.rawBlock) {
          return node.attrs.xml === null
            ? null
            : withAttrs(node, { ...node.attrs, srcId: null });
        }
        if (
          node.type !== docxSchema.nodes.paragraph &&
          node.type !== docxSchema.nodes.table &&
          node.type !== docxSchema.nodes.sdtBlock &&
          node.type !== docxSchema.nodes.sdtEmpty
        ) {
          return node;
        }
        return node.attrs.srcId === null
          ? node
          : withAttrs(node, { ...node.attrs, srcId: null });
      });

function copiedMerges(node: PMNode): PMNode {
  if (node.isLeaf || node.inlineContent) return node;
  return node.type.create(
    withoutContinuedCells(node),
    Fragment.fromArray(node.children.map(copiedMerges)),
    node.marks
  );
}

/**
 * What a move carries, with the merges of every table it takes only part of started over.
 *
 * The two depths say how far the content is open at either end, which is what tells a table cut
 * into from one standing whole beside the cut.
 */
function movedMerges(
  content: Fragment,
  openStart: number,
  openEnd: number
): Fragment {
  const last = content.childCount - 1;
  const moved: PMNode[] = [];
  content.forEach((node, _offset, index) => {
    const start = index === 0 ? openStart : 0;
    const end = index === last ? openEnd : 0;
    const cut = start > 0 || end > 0;
    const role: unknown = node.type.spec.tableRole;
    if (role === "row" || role === "cell") {
      moved.push(copiedMerges(node));
    } else if (cut && !node.inlineContent) {
      const inner = movedMerges(
        node.content,
        Math.max(start - 1, 0),
        Math.max(end - 1, 0)
      );
      moved.push(node.copy(inner));
    } else {
      moved.push(node);
    }
  });
  return Fragment.fromArray(moved);
}

/**
 * Leaves the cells a vertical merge continues in with the table they were read from.
 *
 * A table moved whole takes them along, wherever it stands in what is moved. Rows or cells dragged
 * out of a table leave it standing with its own cells emptied, so what lands is a copy of them
 * whatever the gesture was.
 */
export const dropContinuedCells: SliceNormalizer = (slice, { move }) => {
  const { content, openStart, openEnd } = slice;
  const kept = move
    ? movedMerges(content, openStart, openEnd)
    : Fragment.fromArray(content.content.map(copiedMerges));
  return new Slice(kept, openStart, openEnd);
};

/**
 * Gives a pasted list a number this document defines.
 *
 * A number the destination knows nothing about is exported as a list nothing defines, which the
 * export invariants refuse. The paragraphs that shared such a number still share the one they are
 * given, so a pasted list stays one list, started the way the list button starts one and drawn and
 * written from the destination's own definition from here on.
 *
 * Which of the two kinds it is started as is the one thing the number alone does not say. A copy
 * made in this same session was remembered alongside what its numbers meant there
 * (`./internalChannel`), so a bulleted list comes back bulleted; a number arriving any other way
 * has no kind to be read off it and counts.
 */
export const rekeyNumbering: SliceNormalizer = (slice, context) => {
  const given = new Map<number, number | null>();
  return mapSliceNodes(slice, (node) => {
    if (node.type !== docxSchema.nodes.paragraph) return node;
    const ref = listRefOf(node);
    if (ref === null || context.knownLists.has(ref.numId)) return node;
    const taken = given.has(ref.numId)
      ? (given.get(ref.numId) ?? null)
      : context.startList(context.listKinds.get(ref.numId) ?? "numbered");
    given.set(ref.numId, taken);
    const props =
      taken === null
        ? withListNumbering(node.attrs.pPr, {
            numbering: null,
            indent: { kind: "clearHanging" },
          })
        : withListNumbering(node.attrs.pPr, {
            numbering: { numId: taken, ilvl: ref.ilvl },
            indent: { kind: "keep" },
          });
    return props === null
      ? node
      : withAttrs(node, { ...node.attrs, pPr: props.pPr });
  });
};

/**
 * The nodes that anchor something written outside the paragraph they stand in. A note reference is
 * not one of them: its note travels with the copy and is put in beside it (`duplicateNotes`).
 */
const ANCHORS: Readonly<Record<string, (node: PMNode) => boolean>> = {
  commentStart: () => true,
  commentEnd: () => true,
  commentReference: () => true,
};

/**
 * The elements that call something the package writes elsewhere rather than opening a range, and
 * the number a note draws inside its own body, which stands for nothing in the text it is
 * pasted into.
 */
const REFERENCE_ELEMENTS = [
  "commentReference",
  "footnoteReference",
  "endnoteReference",
  "footnoteRef",
  "endnoteRef",
];

/**
 * The mark a note's own body opens with, which stands for the number that note is called by and
 * names nothing outside its note.
 */
const NOTE_OWN_MARKS = ["footnoteRef", "endnoteRef"];

/**
 * The elements a preserved fragment holds that anchor one, kept as the XML they arrived as.
 *
 * The ranges are the ones the import keeps as hidden markers (`docx/importPolicy`), read from the
 * vocabulary they are declared in rather than restated here, so a marker the reader learns to keep
 * is a marker a paste knows to detach.
 */
const ANCHOR_ELEMENTS: ReadonlySet<string> = new Set([
  ...RANGE_MARKERS,
  ...PERMISSION_MARKERS,
  ...COMMENT_RANGE_MARKERS,
  ...REFERENCE_ELEMENTS,
  ...NOTE_OWN_MARKS,
]);

const PRESERVED: ReadonlySet<string> = new Set([
  "rawBlock",
  "rawInline",
  "rawRunContent",
]);

/** The local name of the element a preserved fragment was opened from */
function preservedName(node: PMNode): string | null {
  const xml: unknown = node.attrs.xml;
  const opening =
    typeof xml === "string" ? /^<\s*(?:[^\s:>/]+:)?([^\s>/]+)/.exec(xml) : null;
  if (opening?.[1] !== undefined) return opening[1];
  const element: unknown = node.attrs.element;
  return typeof element === "string" ? element : null;
}

/** Whether the node is one that anchors something, modelled or preserved */
function isAnchor(node: PMNode): boolean {
  if (ANCHORS[node.type.name]?.(node) === true) return true;
  const name = PRESERVED.has(node.type.name) ? preservedName(node) : null;
  return name !== null && ANCHOR_ELEMENTS.has(name);
}

/**
 * Whether the tables, rows and cells land as nodes of their own that nothing stands for any more
 * where they came from. Cells dragged out of a table leave it standing, and pasted into one go into
 * the rows it has.
 */
function carriersLand({ move, state }: NormalizeContext): boolean {
  return move ? !(state.selection instanceof CellSelection) : !isInTable(state);
}

/**
 * The markup of the bookmarks travelling with the text they are on: those the slice holds whole,
 * which the document no longer does, as after a cut. An empty one at either edge of the slice is on
 * the text left behind, and a drag that leaves a control standing leaves the bookmark on it
 * (`schema/keptControls`). A note takes none, not seeing what the rest of the document holds. An
 * end held on a table, a row or a cell takes the other along where that lands (`carriersLand`).
 */
function travellingMarkers(
  { content, openEnd }: Slice,
  context: NormalizeContext
): ReadonlySet<unknown> {
  const { move, state } = context;
  const { doc } = state;
  const shown = shownIn(content);
  const all = shown(content.size - openEnd);
  const bookmarks = wholeBookmarks(guardedEntries(content)).filter((it) =>
    it.start.node === null || it.end.node === null
      ? carriersLand(context)
      : shown(it.start.to) < shown(it.end.from) ||
        (shown(it.start.from) > 0 && shown(it.end.to) < all)
  );
  if (bookmarks.length === 0) return new Set();
  const ranges = new Set(bookmarks.map(({ range }) => range));
  const left = move
    ? leftOnControls({
        tr: state.tr.deleteSelection(),
        bookmarks: wholeBookmarks(guardedEntries(doc)).filter(({ range }) =>
          ranges.has(range)
        ),
        landing: content,
      })
    : new Set();
  const inNotes = JSON.stringify(storiesOf(doc));
  const held = guardedEntries(doc).flatMap(({ end }) => end ?? []);
  return new Set(
    bookmarks
      .filter(
        ({ range, start }) =>
          (move && !left.has(range)) ||
          (!move &&
            doc.type === docxSchema.topNodeType &&
            !held.some(
              (it) =>
                it.range === range ||
                (it.name !== null && it.name === start.end?.name)
            ) &&
            !inNotes.includes(JSON.stringify(start.xml)))
      )
      .flatMap(({ start, end }) => [start.xml, end.xml])
  );
}

/**
 * Takes the anchors off what is pasted.
 *
 * A comment marker and a bookmark both point at something written elsewhere in the package: the
 * comment, the bookmark's other end. A copy of the marker alone points at the same thing a second
 * time, which is a duplicate identifier the file may not hold and a range the reader cannot close.
 * Nothing here duplicates what they point at, so the anchor goes and the text it stood in stays,
 * which is what Word does with a note it has no body for.
 *
 * A move drop duplicates nothing: the source goes as the drop lands, so a comment's anchors travel
 * with the text they opened. An invisible range moved by one end would stretch over all the text
 * between, so only a bookmark whose whole text moves goes along (`travellingMarkers`). The markers a
 * table, a row or a cell carries move with it, having no other place to stand.
 */
export const detachAnchors: SliceNormalizer = (slice, context) => {
  const travelling = travellingMarkers(slice, context);
  const { move } = context;
  const carriesAll = move && carriersLand(context);
  return mapSliceNodes(slice, (node) => {
    if (travelling.has(node.attrs.xml)) return node;
    if (move ? isRangeMarker(node) : isAnchor(node)) return null;
    return carriesAll
      ? node
      : withoutCarriedMarkers(node, (xml) => travelling.has(xml));
  });
};

/**
 * Gives a pasted note reference a note of its own.
 *
 * A note is written once and called from the text by its id, so a second reference naming that id
 * is one note drawn with one number where the reader made two. The note each reference called was
 * remembered as the slice was copied (`./internalChannel`) - a cut deletes a footnote together
 * with its last reference, so the document no longer holds it by the time the paste lands - and
 * each reference is pasted under a fresh id with a copy of that note beside it.
 *
 * A reference no remembered note answers for points at nothing here: a copy from another editor or
 * another document numbers its notes against its own file, and markup naming one says nothing
 * about what it said. It goes the way the other anchors do.
 */
export const duplicateNotes: SliceNormalizer = (
  slice,
  { move, noteStories, startNote }
) =>
  move
    ? slice
    : mapSliceNodes(slice, (node) => {
        if (node.type !== docxSchema.nodes.noteReference) return node;
        const kind = EDITABLE_NOTE_KINDS.find(
          (candidate) => candidate === node.attrs.kind
        );
        const id: unknown = node.attrs.id;
        if (kind === undefined || typeof id !== "string") return null;
        const story = noteStories.get(storyKey(kind, id));
        if (story === undefined) return null;
        // The XML the reference arrived as names the note it was copied from, so the pasted one
        // is written from its attrs instead
        return withAttrs(node, {
          ...node.attrs,
          id: startNote(kind, story),
          referenceXml: null,
        });
      });

/**
 * Works out again what the pasted paragraphs are drawn with.
 *
 * The values a paragraph and the runs in it carry were resolved against the styles, the defaults
 * and the list definitions of wherever the slice came from, this document's own list definitions
 * after the numbers have just been reissued among them. Resolving them here is what makes the
 * numbering the paste registers the numbering the document is then found to wear.
 */
export const rederiveDisplay: SliceNormalizer = (slice, { state }) => {
  const formatting = documentFormatting(state);
  return mapSliceNodes(slice, (node) => {
    if (node.type !== docxSchema.nodes.paragraph) return node;
    const paragraph = resolveParagraph(xmlAttr(node.attrs.pPr), formatting);
    const inline = node.children.map((child) => {
      const marks = child.marks.map((mark) =>
        mark.type === docxSchema.marks.run
          ? mark.type.create({
              ...mark.attrs,
              format: resolveRun(
                xmlAttr(mark.attrs.rPr),
                paragraph,
                formatting
              ),
            })
          : mark
      );
      return Mark.sameSet(marks, child.marks) ? child : child.mark(marks);
    });
    return node.type.create(
      { ...node.attrs, ...paragraphAttrsOf(paragraph) },
      Fragment.fromArray(inline),
      node.marks
    );
  });
};

export const DEFAULT_NORMALIZERS: readonly SliceNormalizer[] = [
  dropSourceIdentity,
  dropContinuedCells,
  detachAnchors,
  duplicateNotes,
  rekeyNumbering,
  rederiveDisplay,
];

/**
 * The pasted content as this document may hold it, the definitions of the lists the paste starts -
 * the ones a reading started, and the ones a reissued number was taken for - and the notes it puts
 * in beside the references calling them.
 */
export function normalizePasted(
  content: PastedContent,
  state: EditorState,
  move: boolean,
  normalizers: readonly SliceNormalizer[] = DEFAULT_NORMALIZERS
): PastedContent {
  let numbering = documentNumbering(state);
  const known = new Set([
    ...numbering.lists.keys(),
    ...numbering.added.keys(),
    ...numIdsIn(state.doc),
    ...content.newLists.keys(),
  ]);
  const started = new Map<number, NewList>();
  const document = documentOf(state);
  const takenNotes = new Map<NoteKind, Set<string>>();
  const startedNotes = new Map<NoteKey, PMNode>();
  const context: NormalizeContext = {
    state,
    move,
    knownLists: known,
    listKinds: content.listKinds ?? NO_LIST_KINDS,
    noteStories: content.noteStories ?? NO_NOTE_STORIES,
    startNote(kind, story) {
      const ids =
        takenNotes.get(kind) ??
        takenNoteIds(state.doc, kind, document.reservedNoteKeys);
      takenNotes.set(kind, ids);
      const id = nextNoteId(ids);
      ids.add(id);
      startedNotes.set(
        storyKey(kind, id),
        copiedNoteStory(story, document.session)
      );
      return id;
    },
    startList(kind) {
      if (!canStartNewList(state)) return null;
      const list = templateList(kind);
      const taken = allocateList(numbering, known, list);
      numbering = taken.numbering;
      known.add(taken.numId);
      started.set(taken.numId, list);
      return taken.numId;
    },
  };
  const slice = normalizers.reduce(
    (current, normalize) => normalize(current, context),
    content.slice
  );
  return {
    slice,
    newLists:
      started.size === 0
        ? content.newLists
        : (new Map([...content.newLists, ...started]) satisfies NewLists),
    newStories: startedNotes.size === 0 ? content.newStories : startedNotes,
  };
}
