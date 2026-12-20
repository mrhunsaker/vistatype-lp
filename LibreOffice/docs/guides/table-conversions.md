# Table conversion audit

The legacy Word implementation contains several distinct table transformations. They should remain separate Writer services because they have different preservation and layout requirements.

## R-only table to list

The VBA path runs in a prepared temporary document. It styles paragraphs around inline images, optionally applies Keep With Next to all but the final column, optionally creates blank paragraph separators after list groups, converts table rows to paragraph-separated text (including nested tables), inserts a transcriber note, and transfers formatted content back to the original document.

**Port status:** not yet ported as a complete Writer workflow. A direct cell-string flattening implementation would lose important image and formatting behavior.

## No row/column header table to list

The legacy path moves the table to ensure a paragraph before it, applies the List paragraph style, applies List 4 to in-cell paragraphs from image paragraphs onward, converts the table to paragraphs, and adds a transcriber note.

**Port status:** not yet ported as a complete Writer workflow.

## Row/column header table to list

The legacy path requires a header row and at least one data row. It prefixes each data cell with its column heading, appends a colon to first-column values, styles first-column and remaining-column content differently, removes the header row, bolds the first remaining column, then converts the table to paragraph text and adds a transcriber note.

The pure helper `legacy_table_header_cell_is_empty(value)` models the legacy precondition check for the first header cell: remove Word's end-of-cell marker, CR, LF, and NBSP, then trim ordinary spaces and test for remaining text. It accepts raw Word-style range text, not Writer cell objects. It does not inspect embedded objects.\n\nThe pure helper `prepare_header_prefixed_table_list(rows, separator=" ")` implements only the text-prefix transformation. It validates a rectangular matrix with a header row and at least one data row, converts `None` to empty text, strips trailing CR/LF from cell strings, prefixes nonempty column headings, and appends a colon to every first-column data value. It does not trim leading/trailing spaces, run the shared cell cleanup helper, preserve rich header formatting, images, or cell-level paragraph styles. In particular, an empty first-column value becomes `:`; confirm that this matches the intended legacy output before treating the helper as a final user-facing conversion rule.

## Transposition

The legacy transpose routine rejects merged cells, creates a destination table with the row and column counts exchanged, copies each cell's formatted content (including inline images), applies the source table style, and removes the original only after the destination is populated.

The current Writer `transpose_writer_table(doc, table)` follows the destination-first safety pattern and rejects merged/irregular grids, but copies cell strings only. It does not preserve the source table style, character/paragraph formatting, inline graphics, nested tables, or embedded objects. This is a material parity gap, not a cosmetic difference.

## Empty-cell filling

The legacy routine considers a cell empty when `Len(Trim(cCell.Range.Text)) < 3`; the raw string includes Word's end-of-cell and paragraph markers, and VBA `Trim` removes ordinary spaces only. The pure helper `legacy_table_cell_is_empty(value)` models that predicate when supplied the raw range string. It does not inspect embedded objects or determine whether visible graphics are present. The legacy routine can replace qualifying cells with an em dash or `N/A` and records whether any replacement occurred so the transcriber note can describe the change.

Writer's `fill_empty_table_cells(table, replacement)` uses trimmed cell text instead. This is more semantic for ordinary text cells but does not detect image-only or embedded-object-only cells. The current helper returns a replacement count; it does not maintain a document-level flag or generate a transcriber note.

## Transcriber-note insertion

The legacy `Lp_Table_Insert_Transcriber_Note` routine emits a bold **Note** label followed by one of two exact sentences:

- When the option string contains `L`: `: The original table has been changed into a list.`
- Otherwise: `: The original table has been rotated (transposed).`

It then conditionally appends one of two empty-cell disclosures when the document-level flag `Lp_GP_Boolean_1` is true: option `M` adds ` Empty table cells are shown as "—".`; option `N` adds ` Empty table cells are shown as "N/A".`. The note is assigned the `Box Blue` paragraph style and its paragraph's Keep With Next property is toggled. The legacy helper does not itself determine whether the empty-cell flag is true; the fill-empty workflow sets that state.

**Port status:** the pure exported helper `build_table_transcriber_note(conversion, empty_cell_replacement=None)` now produces this exact text and validates the conversion/replacement choices. It does not insert a Writer paragraph, bold the label, apply `Box Blue`, set Keep With Next, or coordinate placement/rollback. No Writer transcriber-note insertion adapter or workflow coordinator exists in the current conversion module. The registered `Prodnote` style name is not the style used by this VBA routine: the legacy note uses `Box Blue`. A Writer implementation should preserve the exact wording and conditional behavior, while explicitly deciding whether to retain the legacy Keep With Next toggle or set the property deterministically. It should also define how multiple converted tables are represented. Tests should assert exact note content, bold label, paragraph style, placement, and the empty-cell branches, including rollback behavior when flattening fails.

The note must be inserted only after the destination content is successfully built. For temporary-document workflows, note creation should occur in the temporary result before transfer, or in the original document after a successful replacement; it must not be appended to the original document before the destructive operation is committed.

## Repeating header row

The VBA table toolset has separate row/column header formatting workflows; it does not map directly to Writer's repeating-header property. The Writer helper `set_table_header_row(table, row_index=0, repeat_header=True)` sets `RepeatHeadline` and `HeaderRowCount`. Only the first row is accepted as a repeating header. The UNO property behavior still requires live integration tests.

## Header case and styling options

The VBA row/column header setup supports title case or uppercase transformation and configurable header color/bold behavior. For tables with both row and column headers, the first column is styled automatic and the first row receives the selected color. For column-header-only tables, the first column's color depends on the selected option. The Writer port does not yet provide a complete equivalent of this option-driven header styling workflow.

## Table cleanup before rotation/list conversion

The legacy cleanup sequence:
1. Removes duplicate paragraph marks in cells.
2. Replaces tabs with spaces.
3. Collapses repeated spaces.
4. Replaces manual line breaks with spaces.
5. Optionally clears bold/italic/underline from the first row and/or first column.
6. Removes trailing paragraph marks before cell-end markers.

**Port status:** no single Writer adapter currently claims full parity. These stages should be split into small operations with explicit options and table-scoped mutation.

## Shared plain-text cleanup groundwork

The exported Writer adapter `clean_writer_table_text(table)` now applies this rule to each cell in a simple rectangular, unmerged table. It preflights the cell count before modifying content and returns the number of changed cells. The adapter is limited to ordinary text cells; it does not detect or preserve images, embedded objects, nested tables, or mixed rich content. Shape errors occur before writes, but a later UNO cell-write failure can leave earlier cells changed. Mock tests cover normalization, idempotency, and preflight rejection; live UNO behavior remains unverified.


Added the pure `clean_table_cell_text(value)` helper for table-to-list preparation. It replaces tabs and manual line feeds with spaces, collapses repeated ordinary spaces, removes trailing CR/LF paragraph terminators, and preserves nonbreaking spaces. It is idempotent for normalized text. It does not alter character emphasis, nested tables, graphics, or Writer cell structure. The exported `clean_writer_table_text(table)` adapter applies it to ordinary-text cells in a simple rectangular, unmerged Writer table; rich-content preservation and live UNO validation remain outstanding.

## Keep With Next and group spacing

The legacy grouping option applies Keep With Next to every content paragraph in each cell except the final column; the VBA code explicitly shortens each cell range to exclude its end-of-cell marker. Its blank-line option is independent of the Keep With Next option: for each cell in the final column, it removes trailing paragraphs whose text is blank after CR removal and NBSP-to-space conversion, retains at least one paragraph, appends a paragraph when the final paragraph has content, and styles the trailing paragraph Normal when more than one paragraph remains. It then collapses duplicate paragraph marks across the document. The macro's option string uses `S` for Keep With Next and `E` for the blank-line separator behavior. Writer must preserve the distinction between cell-end paragraphs and actual content paragraphs, and must not collapse paragraph marks outside the intended conversion scope without parity testing.

## Final-column blank-line grouping

The legacy `E` option removes trailing blank paragraphs from each final-column cell, after removing carriage returns and converting NBSPs to ordinary spaces for the blank test. It retains at least one paragraph. If the final retained paragraph contains content, it appends an empty paragraph as the group separator. Tabs and other whitespace are not trimmed by this legacy predicate.

The pure exported helper `prepare_final_column_group_paragraphs(paragraphs)` models that text-level rule and returns a new list without mutating its input. It does not apply the legacy Normal style to the trailing separator, identify Writer cell-end paragraphs, or collapse duplicate paragraph marks across the document. Those operations remain part of the unimplemented Writer workflow and require live UNO fixtures.

## Image paragraphs inside cells

The legacy helper enumerates each cell's `InlineShapes`. For each inline image, it inserts a paragraph mark before the image when the image is not already at a paragraph start (or inserts one at the start of the cell when the image begins the cell). It then re-identifies the image paragraph from the cell's paragraph collection, removes list numbering from the paragraph immediately above and applies `List 2`, then removes numbering from the image paragraph and every following paragraph in that cell and applies `List 4`. The helper does not enumerate floating/anchored shapes; treating anchored graphics as covered legacy behavior would overstate parity.

A Writer implementation should therefore first target inline graphic objects and reproduce the paragraph-boundary and style transitions without retaining stale UNO paragraph references after text mutation. Anchored graphics require a separately specified extension, not an assumed parity requirement. Until a live UNO fixture verifies enumeration and mutation behavior, no image-aware Writer adapter should be marked implemented.

## Pseudo-columns and real columns

- Pseudo-columns remain a Writer table. The current adapter rebuilds a rectangular table with row-major text; it does not preserve formatting or embedded objects.
- Real columns convert table content to paragraphs and then apply multi-column section layout. Only the table-to-text stage exists. Section isolation and Writer TextColumns configuration remain deferred pending live UNO validation.

## Conversion sequencing and parity boundaries

The three table-to-list workflows share cleanup and image-aware paragraph styling, but they are not interchangeable:

| Workflow | Required source shape | Distinct transformation | Current reusable groundwork | Missing Writer-level behavior |
|---|---|---|---|---|
| R-only | Prepared document with one table | Flatten table rows, preserve nested-table text, apply image/list grouping and optional group glue | Plain cell cleanup; paragraph KeepWithNext primitive | Temporary-document orchestration, nested-table traversal, rich-content transfer, image-aware styling, note insertion, source replacement |
| No row/column header | Table without header semantics | Apply List style and image-aware List 4 grouping, then flatten | Plain cell cleanup | Table-to-paragraph conversion with formatting/object retention, image handling, note insertion and replacement |
| Row/column header | Header row plus at least one data row | Prefix each data cell with its column label; colon-terminate first-column values; distinguish first and later data columns | Pure header-prefix transformation | Header style/case options, rich cell preservation, image-aware grouping, note insertion and replacement |

The pure helpers are preparation stages, not complete workflows. A caller must not treat successful text transformation as evidence that a Writer table has been safely converted. The production orchestration layer should preflight table shape and object types, capture source content, build a destination, verify it, then replace/dispose the source. A failed destination build must leave the source intact.

## Safety constraints

- Reject merged or irregular tables unless a workflow explicitly supports them.
- Capture source content before mutation.
- Prefer destination-first replacement with rollback where possible.
- Keep source content available until the replacement is populated.
- Report text-only conversion limitations to callers.
