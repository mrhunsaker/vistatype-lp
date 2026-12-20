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

The pure helper `prepare_header_prefixed_table_list(rows, separator=" ")` implements only the text-prefix transformation. It does not preserve rich header formatting, images, or cell-level paragraph styles.

## Table cleanup before rotation/list conversion

The legacy cleanup sequence:
1. Removes duplicate paragraph marks in cells.
2. Replaces tabs with spaces.
3. Collapses repeated spaces.
4. Replaces manual line breaks with spaces.
5. Optionally clears bold/italic/underline from the first row and/or first column.
6. Removes trailing paragraph marks before cell-end markers.

**Port status:** no single Writer adapter currently claims full parity. These stages should be split into small operations with explicit options and table-scoped mutation.

## Keep With Next and group spacing

The legacy grouping option applies Keep With Next to paragraphs in each cell except the final column. Its blank-line option cleans trailing blanks in each final-column cell, appends a Normal paragraph when needed, then collapses duplicate paragraph marks. Writer must preserve the distinction between cell-end paragraphs and actual content paragraphs.

## Image paragraphs inside cells

The legacy helper inserts paragraph boundaries around inline images, styles the paragraph before each image as List 2, and styles the image paragraph and following paragraphs as List 4. A Writer implementation must handle inline and anchored graphics and avoid invalidating paragraph enumerations while mutating text.

## Pseudo-columns and real columns

- Pseudo-columns remain a Writer table. The current adapter rebuilds a rectangular table with row-major text; it does not preserve formatting or embedded objects.
- Real columns convert table content to paragraphs and then apply multi-column section layout. Only the table-to-text stage exists. Section isolation and Writer TextColumns configuration remain deferred pending live UNO validation.

## Safety constraints

- Reject merged or irregular tables unless a workflow explicitly supports them.
- Capture source content before mutation.
- Prefer destination-first replacement with rollback where possible.
- Keep source content available until the replacement is populated.
- Report text-only conversion limitations to callers.
