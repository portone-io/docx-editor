# Preservation tiers

## What a tier is

WordprocessingML admits far more elements at each level than an editor models. What a reader does with the rest decides how much of the file survives an edit, so the answer is written down once, per level, rather than being implied by which cases a `switch` happens to cover.

Every element the readers may meet carries one of six tiers.

| Tier | What it means |
| --- | --- |
| `model` | A reader turns it into an editable node. |
| `marker` | One end of a range: invisible, and never left in the file without its pair. |
| `ignorable` | A trace the producer regenerates: invisible, and an edit may drop it. |
| `runContent` | A `CT_R` child kept verbatim inside its run, wearing the run's formatting. |
| `inline` | A paragraph child kept verbatim beside the runs. |
| `block` | A body, cell or control child kept verbatim as a block placeholder. |

Beside the tier, a rule says how the element is drawn (`hidden`, `text`, `break`, `chip`) and whether the deletion guard answers for it.

## Demotion is a structure failure, not a vocabulary

The tiers are grouped by the content model each level has in `wml.xsd`, one sub-table per level: `body`, `sdtContent`, `tbl`, `tr`, `tc`, `p`, `wrapper`, `r`. An element a sub-table does not name falls to the narrowest preservation that level has a node for. A run child stays inside its run, a paragraph child beside the runs, a block stays a block, so an element nobody modelled costs that element and nothing around it, whatever depth it was met at.

Two levels are the exception. `tbl` holds rows and `tr` holds cells, and neither has a node a stranger could be kept in, so an element they do not name stands the whole table down as one placeholder and the fidelity report says so with `table-demoted`.

What those two levels do name as `marker` or `ignorable` is invisible, so it needs no node of its own: it is carried on the child before it - a row's on the cell it followed, a table's on the row - and written back in the same spot. A cell that only continues a vertical merge has no node either, so what followed it is kept with that cell on the cell its merge starts at ([Table cell layout](./tableCellLayout.md)).

The level rather than the element name is what the sub-tables are keyed by, because the same name means different things in different places. `w:sdt` is a content control a paragraph reader unwraps, a wrapper around one cell under `w:tr`, a wrapper around one row under `w:tbl`, and a container of blocks under `w:body` and inside a cell. Keys are Clark names (`{namespace}localName`) so that `m:oMath`, which is not WordprocessingML at all, sits in the same map.

Each of the two wrappers is read onto the node it stands around, so neither level needs a node of its own for it: what the control states rides on the cell or on the row, and the export puts the wrapper back there. A wrapper the reader cannot hang on one node still stands the table down: a control holding anything but the one cell or row, whether that is several of them or another control; a control around a cell or a row that only continues a vertical merge, since there is no node its lock could be read off and an edit to the merge would reach past it; and a control whose own shape the reader does not write. [Content controls](./contentControls.md) gives the ground for each.

A block-level control is read as a container of the same block content the level around it takes, so it has a sub-table of its own: `sdtContent`. A control whose type the specification restrains to a single run - `w:text`, `w:picture`, `w:date`, `w:comboBox`, `w:dropDownList`, `w14:checkbox` - stays the block placeholder every such control used to be, since a container taking any run of blocks would let a single Enter break that restraint. Those restrained types stay placeholders; the one control that leaves the tier is the one whose `w:sdtContent` is absent or empty, which is read as a node of its own that holds nothing and draws nothing, since a container of blocks has no way to say "nothing". [Content controls](./contentControls.md) holds the rest.

At the `p` and `wrapper` levels a control with nothing inside it is read as a node of its own as well ([Content controls](./contentControls.md)). So of the `w:sdt` those two levels meet, the `inline` tier keeps only the shapes this editor does not write back, which is `docx/sdt`'s list: one carrying no `w:sdtPr`, and one whose content element carries an attribute, does not stand last, or stands under another prefix. The tier holds much else besides - the revision containers, `w:fldSimple`, the math elements, and every `p` child no row names - and a control holding nothing leaves no fidelity note behind, the way a `w:r` holding no characters leaves none: that run is read as a node of its own carrying its formatting ([Formatting hierarchy](./formattingHierarchy.md)).

## Why `w:lastRenderedPageBreak` is ignorable

Part 1 §17.3.3.13 defines `w:lastRenderedPageBreak` as the position at which the producer's own layout last broke the page. It is a cache of a rendering, not content the document asserts, and a producer rewrites it whenever it lays the document out again. It is therefore kept where it stood and drawn as nothing, and an edit that drops it is refused by nothing: the file says the same thing without it.

This matters more than it sounds. Word writes one on every page of a document it has laid out, so a reader that stood a paragraph down for an element it did not model stood down one paragraph per page of every real file.

## Why the pieces of a field are guarded

Part 1 §17.16.18 defines a complex field as a `w:fldChar` of type `begin`, the instruction that follows it as `w:instrText`, an optional `w:fldChar` of type `separate`, the result last drawn for it, and a `w:fldChar` of type `end`. The field is those pieces read in that order; one of them taken away leaves the rest saying something the file never said, and nothing this editor writes can put such a piece back.

They are therefore `guarded`, alongside the range markers whose two ends a document falls apart without: `w:bookmarkStart`/`w:bookmarkEnd` (§17.13.6), `w:permStart`/`w:permEnd` (§17.13.7), and the move ranges of §17.13.5. For preserved nodes the guard reads that attribute. Markers carried in a table, row or cell attribute have no node of their own: the guard reads their XML using the same range-marker vocabulary as the policy (`src/ooxml/rangeMarkers.ts`), ignoring producer traces such as `proofErr`. It compares those markers and guarded nodes together in document order.

A container that carries its content whole is not guarded. A `w:ins`, a `w:del`, a `w:fldSimple` or a `w:smartTag` says everything it says inside itself, so removing it removes a self-contained piece of the document and leaves nothing dangling. Those are drawn as chips a reader can select and delete. One that holds a single end of a range, the other standing outside it, is the exception and is guarded (`src/docx/importPreserved.ts`).

## What each level's table was written from

| Level | Content model |
| --- | --- |
| `r` | `CT_R`: `EG_RPr` and `EG_RunInnerContent` |
| `p` | `CT_P`: `w:pPr` and `EG_PContent` |
| `wrapper` | `CT_SdtContentRun` and `CT_Hyperlink`, both `EG_PContent` |
| `body` | `CT_Body`: `EG_BlockLevelElts` and the closing `w:sectPr` |
| `sdtContent` | `CT_SdtContentBlock`: `EG_ContentBlockContent`, which is `CT_Body` without `w:altChunk` and without the closing section |
| `tc` | `CT_Tc`: `w:tcPr` and `EG_BlockLevelElts` |
| `tbl` | `CT_Tbl`: `EG_RangeMarkupElements`, `w:tblPr`, `w:tblGrid`, `EG_ContentRowContent` |
| `tr` | `CT_Row`: `w:tblPrEx`, `w:trPr`, `EG_ContentCellContent` |

`src/docx/importPolicy.test.ts` expands each of those types out of the committed schema, groups and cross-schema references followed, and compares the result with the sub-table in both directions. An element the schema admits at a level and the table does not name fails there, except for the ones `tbl` and `tr` demote, which the test names one by one.

`EG_CellMarkupElements` (`w:cellIns`, `w:cellDel`, `w:cellMerge`) is not a row child. `wml.xsd` references it only from `CT_TcPr`, so those three travel inside a cell's properties rather than at the level a reader walks.
