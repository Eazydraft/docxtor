# Patch types

## `replace_text`

Replace a substring in a paragraph. Formatting of the original text is preserved.

```ts
{
  type: "replace_text",
  target: "p1",           // paragraph ID
  find: "valid",          // exact substring to find
  replace: "enforceable", // replacement text
  occurrence: 1,          // which occurrence (1-based, default: 1)
}
```

**Inline formatting markers in `find` and `replace`:** You can include GFM/HTML markers (`**bold**`, `_italic_`, `~~strikethrough~~`, `<u>underline</u>`) in these fields. Markers in `find` are stripped before matching against the plain paragraph text. Markers in `replace` are parsed and create properly formatted OOXML runs:

```ts
{
  type: "replace_text",
  target: "p1",
  find: "old text",                        // matches plain text "old text"
  replace: "**bold** and _italic_ text",   // creates bold and italic runs
}
```

This also works for `insert_text` (`anchor` and `text`), `delete_text` (`find`), `insert_paragraph`, `append_text`, `replace_cell_text`, `add_list` / `add_list_item`, `add_header` / `add_footer` and `add_comment`.

Rules that keep ordinary document text intact:

- A `_` is an italic marker only when it stands alone at a word boundary. Runs of underscores (`Name: ______`, `a(n) __________`) and intra-word underscores (`snake_case`) are literal.
- A single `*` is literal (`5 * 3`); only `**` toggles bold.
- Backslash escapes write the character itself: `\_`, `\*`, `\~`, `\<` and `\\` give `_`, `*`, `~`, `<` and `\`. Any other backslash is kept.
- To skip marker parsing altogether, set `markers: false` on the patch or `inlineMarkers: false` in the options; the text (and `find`) is then used verbatim:

```ts
{ type: "replace_text", target: "p1", find: "[AMOUNT]", replace: "**TBD** _____", markers: false }
// paragraph text now contains the literal "**TBD** _____"
```

**Line breaks.** A soft line break (`w:br`, `w:cr`) is one `\n` in paragraph text, both in projections and in the text that `find` / `occurrence` are resolved against, so offsets computed from a projection always line up. `find` may span a break (`"By:\nName:"`), and `\n` in `replace` / `text` becomes a `w:br` (`insert_paragraph` and `append_text` are the exception: there `\n` starts a new paragraph).

**Tabs.** A tab (`w:tab`, and the positional `w:ptab`) is one `\t` in paragraph text, in the same way. `find` and `anchor` match it as `\t`, exactly: a clause typed in Word as a number, a tab and its text is `"17.2\tFor goods"`, and neither `"17.2 For goods"` nor `"17.2For goods"` matches. `\t` in `replace`, `text` and the other text fields of every patch writes a `<w:tab/>`, never a raw tab character inside `w:t`. In JSON a tab is written `"\t"`; no other syntax is needed, and inline formatting markers are unaffected.

```ts
{ type: "replace_text", target: "p770", find: "17.2\tFor goods", replace: "17.2\tFor Goods" }  // the tab is kept
{ type: "insert_text", target: "p12", position: "after", anchor: "By:", text: "\t____________" } // adds a tab
{ type: "delete_text", target: "p12", find: "\t" }                                               // removes one
```

A tab that an edit keeps is the element the document had: a `w:ptab` stays a `w:ptab` with its alignment and leader. Only a tab that is new in the replacement text is written as a plain `w:tab`. A tracked deletion that spans a tab holds the `w:tab` inside the `w:del` run, so rejecting it restores the original.

In `append_text`, a tab at the start of a list line (`\t- item`) is still indentation, one level per tab; a tab inside the item's text is a tab.

## Footnotes and endnotes

The paragraphs of a footnote or endnote have ids of their own, `fn1.p0` and `en1.p0`, where the number is the one in the note's mark (`[^1]`, `[^e1]`; see [ids](ids.md)). They are targets like any other paragraph:

```ts
{ type: "replace_text", target: "fn1.p0", find: "World Bank", replace: "Bank Group" }
{ type: "add_comment", target: "en2.p0", find: "Schedule 2", text: "Check the schedule number." }
```

`replace_text`, `insert_text`, `delete_text`, `apply_formatting`, `apply_style`, `add_comment` and `insert_paragraph` work in a note, tracked or not, and change `word/footnotes.xml` or `word/endnotes.xml` only. `acceptAllRevisions` and `rejectAllRevisions` resolve the changes in notes with the rest.

Not supported: adding a note, and deleting one. A note keeps the paragraph that holds its number, so `delete_paragraph` (and `remove_list_item`) on that paragraph, or on a note's only paragraph, fails validation; `delete_text` removes its text. The reference in the body is not text: an edit beside it leaves it in place, and a replacement that spans it keeps it, after the new text.

## `insert_text`

Insert text before or after an anchor string.

```ts
{
  type: "insert_text",
  target: "p2",
  position: "after",      // "before" or "after"
  anchor: "terms:",       // anchor text to locate
  text: " and conditions",
  occurrence: 1,
}
```

Without an `anchor` (omitted, or `""`), the text goes at the start of the paragraph with `position: "start"` and at its end with `position: "end"`. This is how an empty paragraph or table cell is filled, such as the blank cell beside `Date:` in a signature block:

```ts
{ type: "insert_text", target: "tbl1.r5.c1.p0", position: "start", text: "June 22, 2026" }
```

- A cell must hold a paragraph to be filled. A cell with none (a malformed file) is refused: `Paragraph "tbl0.r0.c1.p0" not found: the cell tbl0.r0.c1 holds no paragraph`.
- In a paragraph with no text, `"start"` and `"end"` both fill it. The new run takes the run properties of the paragraph mark (`w:pPr/w:rPr`) when there are any, so the text has the cell's font and size. Tracked, it is one `w:ins`; accepting it gives the same XML as the untracked fill.
- A paragraph with no text that holds an empty content control (a field with neither text nor prompt) is filled inside the control, under the control's rules: a locked control is refused, and a drop-down list takes one of its items. With several controls, `"start"` fills the first and `"end"` the last.
- In a paragraph with text, the insertion joins the first run (`"start"`) or the last (`"end"`) and takes its formatting.
- `"before"` or `"after"` with no anchor means the start. `anchor: null` in JSON is read as no anchor. `"start"` and `"end"` with an anchor fail validation.

## Text in another paragraph

When the `find` of a `replace_text`, `delete_text`, `replace_cell_text` or `add_comment`, or the `anchor` of an `insert_text`, is not in the target paragraph but is in others, the error names them:

```
Text "Version 2.1" not found in paragraph "tbl2.r0.c0.p0" (occurrence 1); it is in tbl2.r0.c0.p1 (use that as the target)
```

Up to 20 ids are listed. The check runs only when a patch has already failed. When the target holds the text but not the `occurrence` asked for, the error is left as it is: the occurrence is wrong, not the target.

## `delete_text`

Delete a substring from a paragraph.

```ts
{
  type: "delete_text",
  target: "p5",
  find: "DRAFT - ",
  occurrence: 1,
}
```

## Text patches inside a content control

Text in a Word content control (a form field) is paragraph text, so `replace_text`, `insert_text`, `delete_text` and `replace_cell_text` reach it with no extra syntax. What the patch does depends on the control the match lies in:

| The match is in | The patch |
|---|---|
| the prompt of an empty control (`{field: …}` in the view) | **fills the control**: the whole prompt goes, the new text replaces it, and the control stops being flagged as empty |
| a filled rich-text or plain-text control | is an ordinary text edit, made inside the control |
| a drop-down list | must leave the control holding one of its list items, or it fails and names the items; `w:lastValue` follows |
| a combo box | takes a list item or any other text |
| a date picker | writes the text as given; when it reads as a date (`2026-11-11`, `11 November 2026`, `November 11, 2026`) the control's `w:fullDate` is set too |
| a checkbox | must replace one glyph by the other (`☐` ↔ `☒`); `w14:checked` flips with it. [`set_checkbox`](#set_checkbox) does the same without the glyph |

Filling an empty control:

```ts
{ type: "replace_text", target: "p7", find: "Insert Title for Contract", replace: "Supply of Widgets" }
```

- A prompt is not document text, so every run of it is removed even when `find` matches only part of it: replacing `Insert` with `Supply` gives `Supply`, not `Supply Title for Contract`. `insert_text` anchored on a prompt fills the control with its `text` in the same way.
- The new text is one run. It takes the control's own run properties (`w:sdtPr/w:rPr`) when the control has them and the paragraph's defaults otherwise, never the grey prompt style.
- `w:showingPlcHdr` is removed and `w:placeholder` is kept, so Word can show the prompt again if the field is emptied.
- From the command line, `replace` may name text around the field as well (`--find "Title: Insert name" --replace "Title: Jane Roe"`): the field gets the replacement without the unchanged text outside it.
- With `trackRevisions` the fill is one `w:ins` and no `w:del`. Rejecting it leaves the control empty rather than bringing the prompt back: the prompt text lives in the glossary part, which docxtor does not read. Word shows an empty field and restores the prompt on the next edit.

`insert_text` next to a control lands on the anchor's side of its edge: text inserted before a word that follows a control, or after a word that precedes one, stays outside the control; text inserted before the control's first word or after its last goes inside.

Refused, with a message that says why:

- an edit that would leave a control empty ("clearing a content control is not supported"), and deleting a prompt;
- a match that starts inside a control and ends outside it, or the reverse, including the edge of a control nested in another: edit the two parts separately. The message names the innermost control whose edge is crossed;
- a picture control;
- **any change inside a closed control.** A control is closed when it is locked against editing (`w:lock` `contentLocked` or `sdtContentLocked`) or data-bound (`w:dataBinding`: Word overwrites its content from a custom XML part when the file is opened, so the edit would be lost). The control may sit anywhere around the target: in the paragraph, around it, around its cell, its row or its table, at any depth of nesting. This covers the text patches, `set_checkbox`, `apply_formatting`, `apply_style`, `insert_paragraph`, `delete_paragraph`, the list patches (`add_list_item`, `remove_list_item`, `convert_to_list`, `remove_list`, `set_list_properties`), `add_table` and `add_list` with `afterId`, `add_table_row` and `delete_table_row`;
- **removing something that holds a locked control.** `delete_paragraph`, `remove_list_item` and `delete_table_row` are refused when the paragraph or row holds a control with any `w:lock`, at any depth: one locked against deletion (`sdtLocked`) would go with it, and one locked against editing would lose its content. A control wrapped around the paragraph is not removed with it, so a lock against deletion there does not stop the patch;
- `insert_paragraph`, `add_list_item`, `add_table` and `add_list` next to a paragraph or table wrapped by an empty control or by one that holds a single value (plain text, date, drop-down list). Inside a filled rich-text control they work, and the new content lands inside the same control. `add_table_row` puts the new row next to the row it copies, so inside a control wrapped around that row.

What these rules leave alone:

- `add_comment` is allowed on text in a closed control: a comment changes no content. Filling a control or ticking a checkbox keeps a comment anchored on it.
- A data-bound control may be removed whole, with the paragraph or row that holds it. Only edits to its content are refused.

### Text patches and Word fields

A field shows a result that Word works out again whenever it updates fields: a cross-reference's clause number (`REF`), a page number, a date, a table of contents. The result is part of the paragraph's text, so a find can reach it, but an edit there would be lost at the next update. `replace_text`, `delete_text`, `insert_text` and `replace_cell_text` are refused, with nothing written, when they would change such a result:

- a replacement or a deletion that covers any of its characters;
- an insertion inside it, or right after its last character, where the inserted run would join the result. An insertion before its first character goes before the field, where Word puts text typed there, also when the field starts the paragraph.

The field may begin in an earlier paragraph: every paragraph of a table of contents is refused. The text around a field stays editable, and so do two kinds of field whose result Word keeps as typed: a hyperlink's text (`HYPERLINK`) and a legacy form text field (`FORMTEXT`). To change a cross-reference, change the text it points to, or update the fields in Word.
- `acceptAllRevisions` and `rejectAllRevisions` resolve tracked changes wherever they are, inside a locked control too: they settle edits already in the file.
- `add_header`, `add_footer`, `remove_header` and `remove_footer` write or drop a whole header or footer part and do not look at the controls in it.
- Deleting the only row a control wraps removes that control with it, since an empty control is not valid in a table.

Limits to know:

- A control with no text at all (`{field:}` in the view) has nothing for a text patch to match, so docxtor cannot fill it. This is the state a rejected tracked fill leaves; Word restores the prompt on the next edit there.
- The values a typed control stores next to its text (`w:lastValue`, `w:fullDate`, `w14:checked`) are not revision-tracked. After a tracked change to such a control is rejected, the text is back to the old value and the stored value still says the new one.

Repeating sections are shown as their content; adding or removing an item is not supported. docxtor does not create content controls.

## `append_text`

Append a new paragraph to the end of the document body (or a header/footer). No `target` needed — this is a document-level operation. Particularly useful with `Docxtor.create()` to build documents from scratch.

```ts
{
  type: "append_text",
  text: "New paragraph at the end",
}
```

To append to a header or footer instead of the body, use `container`:

```ts
{
  type: "append_text",
  text: "Updated: {{DATE}}",
  container: { type: "footer", variant: "default" },
}
```

When sections have different headers or footers of that variant, say which with `section` (1-based, in document order): `container: { type: "header", variant: "first", section: 2 }`. Without it the patch fails validation with a message that lists the sections. Sections that share one header part need no `section`: either names the same part. The same applies to `container` on `add_table` and `add_list`.

**Field placeholders:** Text supports `{{FIELD}}` placeholders that are converted to proper OOXML field codes. Supported fields: `{{PAGE}}` (current page number), `{{NUMPAGES}}` (total page count), `{{DATE}}`, `{{TIME}}`, `{{FILENAME}}`. Field placeholders and inline formatting can be combined in the same text:

```ts
{
  type: "append_text",
  text: "**Page** {{PAGE}} of {{NUMPAGES}}",
}
```

The new paragraph gets the next available ID (e.g., `p3` if the last paragraph is `p2`) and is immediately available for subsequent patches in the same batch:

```ts
doc.applyPatches([
  { type: "append_text", text: "Conclusion paragraph" },
  { type: "apply_formatting", target: "p3", find: "Conclusion", formatting: { bold: true } },
]);
```

**Newline handling:** If the text contains `\n` characters, each line becomes a separate `w:p` paragraph in the OOXML output. For example, `"Line one\nLine two\nLine three"` creates three paragraphs, each with its own sequential ID. This matches how Word represents distinct paragraphs and ensures proper rendering.

```ts
// Creates 3 separate paragraphs: p1, p2, p3
doc.applyPatches([
  { type: "append_text", text: "First line\nSecond line\nThird line" },
]);
// doc.getParagraphs() → [..., { id: "p1", text: "First line" },
//                              { id: "p2", text: "Second line" },
//                              { id: "p3", text: "Third line" }]
```

**Markdown table support:** If the text contains a markdown table (pipe-delimited rows with a `| --- |` separator line), it is automatically converted to a real OOXML table (`w:tbl`) with TableGrid styling and visible borders. Plain text before and after the table becomes normal paragraphs.

```ts
// Creates an actual table in the document
doc.applyPatches([
  { type: "append_text", text: "| Name | Age |\n| --- | --- |\n| Alice | 30 |\n| Bob | 25 |" },
]);
// doc.getTables() → [{ id: "tbl0", rows: [{ cells: ["Name", "Age"] }, ...] }]
```

**Markdown list support:** If the text contains markdown list syntax (`- ` for bullets, `1. ` for ordered), items are converted to real OOXML list paragraphs with proper numbering definitions in `word/numbering.xml`. Nesting uses 2-space indentation.

```ts
// Creates a bullet list with nesting
doc.applyPatches([
  { type: "append_text", text: "- First item\n- Second item\n  - Sub-item\n- Third item" },
]);

// Creates an ordered list
doc.applyPatches([
  { type: "append_text", text: "1. Step one\n2. Step two\n3. Step three" },
]);
```

Mixed content works naturally — text lines become paragraphs, table blocks become tables, list blocks become list paragraphs:

```ts
doc.applyPatches([
  {
    type: "append_text",
    text: "Summary:\n| Metric | Value |\n| --- | --- |\n| Revenue | $1M |\nEnd of report.",
  },
]);
// Creates: paragraph "Summary:", then a table, then paragraph "End of report."
```

With revision tracking enabled, each appended paragraph's run is wrapped in `w:ins`, and each table row gets `w:ins` in its `w:trPr` and around the runs of its cells, so all content appears as tracked insertions in Word.

## `insert_paragraph`

Insert one or more new paragraphs immediately before or after an existing paragraph — in the body, inside a table cell (a sibling `w:p` in the same `w:tc`), or in a header/footer.

```ts
{
  type: "insert_paragraph",
  target: "p12",                 // or "para:4F2A1C7B"
  position: "after",             // "before" | "after"
  text: "Landlord shall indemnify, defend and hold harmless Tenant ...",
  inheritStyle: true,            // default true
}
```

- `text` supports inline formatting markers (`markers: false` writes it verbatim) and `{{FIELD}}` placeholders; `\n` creates multiple paragraphs, inserted contiguously in the given order. Markdown tables and lists are **not** supported here (the validator rejects them) — use `add_table` / `add_list` with `afterId`.
- `inheritStyle` copies the target's `w:pPr` (paragraph style, numbering `numId`/`ilvl`, indentation, spacing — not section breaks or revision state) and gives the new text the formatting of the target's last run, which is what Word does when you press Enter at the end of a paragraph.
- New paragraphs get the next free positional id in the target's container (e.g. `p13`, `tbl0.r1.c0.p1`), a fresh `paraId` when the part declares `w14`, and are addressable by later patches in the same batch.
- With `trackRevisions`, the runs are wrapped in `w:ins` **and** the paragraph mark carries `w:pPr/w:rPr/w:ins`, so accepting the change leaves exactly one new paragraph and no stray blank one. Rejecting it removes the new paragraph, also when it was inserted after the last paragraph of the body or of a table cell, or before a table, where it has no next paragraph to merge into. If another author has since added text to it, the paragraph stays with that text.

## `delete_paragraph`

Delete a whole paragraph.

```ts
{ type: "delete_paragraph", target: "p12" }   // or "para:4F2A1C7B"
```

- With `trackRevisions`: every run is wrapped in `w:del` (`w:t` → `w:delText`, `w:instrText` → `w:delInstrText`) and the paragraph mark gets `w:pPr/w:rPr/w:del` — Word's convention for a deleted paragraph. Runs already inside a `w:ins` by the same author are removed outright rather than double-marked; another author's insertion gets the `w:del` nested inside it. Accepting removes the paragraph with no empty paragraph left behind.
- Without tracking: the `w:p` is removed. The only paragraph of a table cell is emptied instead, since a cell must keep one paragraph.

## `add_comment`

Attach a Word comment to a paragraph or to a substring of it. Creates `word/comments.xml` (with its relationship and content type) on demand.

```ts
{
  type: "add_comment",
  target: "p12",                 // or "para:4F2A1C7B"
  find: "recapture",             // optional: anchor the comment to this text (occurrence? default 1)
  text: "Delete per firm rule R-12.\nSecond paragraph of the comment.",
  author: "USI Legal AI",        // defaults to PatchOptions.revisionAuthor, then "docxtor"
  initials: "ULA",               // optional; derived from author if omitted
}
```

The comment date comes from `PatchOptions.revisionDate` (default: now). Comments are left alone by `acceptAllRevisions` / `rejectAllRevisions`.

## `set_checkbox`

Check or uncheck a checkbox content control without knowing which glyph it shows.

```ts
{
  type: "set_checkbox",
  target: "p40",          // the paragraph holding the checkbox
  checked: true,
  occurrence: 1,          // which checkbox in the paragraph (1-based, default: 1)
}
```

A checkbox control wrapped around a whole paragraph or cell changes only the run that shows its glyph; the other text there is left alone, and editing it is refused. If no run holds just the glyph, `set_checkbox` is refused rather than rewrite the paragraph. The one exception is a control that holds a single, completely empty paragraph (as rejecting a change can leave it): the glyph is written into that paragraph. In a control with several paragraphs, an empty one is refused like any other.

The glyph, its font and `w14:checked` change together, using the control's own `w14:checkedState` / `w14:uncheckedState` (Word's defaults are `☒` and `☐` in MS Gothic). Setting the state the checkbox already has changes nothing. With `trackRevisions` the old glyph becomes a deletion and the new one an insertion; `w14:checked` is not itself revision-tracked, so after such a change is rejected it still says the new state while the glyph shows the old one.

Only checkbox content controls are handled. Legacy form-field checkboxes and plain `☐` characters are ordinary text.

## `replace_cell_text`

Replace text in a table cell paragraph (same as `replace_text` but uses the cell's paragraph ID).

```ts
{
  type: "replace_cell_text",
  target: "tbl0.r1.c0.p0",
  find: "TBD",
  replace: "Confirmed",
}
```

## `add_table_row`

Add a row to a table. The new row copies the structure (cell properties, widths) of the row it is inserted after (the first row for `afterRow: -1`). Content controls in that row are not copied: the new row gets plain cells, so no control appears twice. Each new cell holds one paragraph with the given text and the first paragraph's properties (alignment, style); the other paragraphs, tables, links and bookmarks of the copied cell are not copied. Tracked changes of the copied row (its insertion or deletion, and those of its cells and paragraph marks) are not copied either: the new row is never shown as another author's change, and accepting the source row's deletion does not remove it.

```ts
{
  type: "add_table_row",
  target: "tbl0",
  afterRow: 1,            // insert after row index 1; use -1 to insert at the beginning
  cells: ["Col A", "Col B", "Col C"],
}
```

With revision tracking, the row gets `w:ins` in its `w:trPr`, and the runs of each cell are wrapped in `w:ins`, so Word shows the new text as inserted.

## `delete_table_row`

Delete a row from a table.

```ts
{
  type: "delete_table_row",
  target: "tbl0",
  row: 2,                 // 0-based row index
}
```

## `add_table`

Add a new table to the document body (or a header/footer). This is a document-level operation — no existing table is required. The table is created with TableGrid styling (visible single borders).

```ts
{
  type: "add_table",
  headers: ["Name", "Age", "Role"],           // optional header row
  rows: [["Alice", "30", "Engineer"], ["Bob", "25", "Designer"]],
}
```

Use `afterId` to insert the table after a specific paragraph or table. If omitted, the table is appended to the end of the document (before `w:sectPr`).

```ts
{
  type: "add_table",
  afterId: "p2",          // insert after paragraph p2
  headers: ["Item", "Qty"],
  rows: [["Widget", "10"]],
}
```

To add a table inside a header or footer, use `container`:

```ts
{
  type: "add_table",
  headers: ["A", "B"],
  rows: [["1", "2"]],
  container: { type: "header", variant: "default" },
}
```

> **Note:** `afterId` is not supported when `container` is set. Container-targeted tables are always appended to the end of the header/footer. The validator will reject patches that specify both.

Headers are optional. If provided, they become the first row of the table. All rows (and headers, if present) must have the same number of cells.

```ts
// Table without headers
{ type: "add_table", rows: [["A", "B"], ["C", "D"]] }
```

With revision tracking, every row in the new table gets `w:ins` in its `w:trPr`, and the runs of every cell are wrapped in `w:ins`, as Word marks a table it inserts.

## `apply_formatting`

Apply inline formatting to a substring or an entire paragraph. Only touches `w:rPr` on targeted runs -- never modifies global styles, paragraph properties, or theme definitions.

```ts
{
  type: "apply_formatting",
  target: "p1",
  find: "important",       // exact substring; omit to format the entire paragraph
  occurrence: 1,           // which occurrence (1-based, default: 1)
  formatting: {
    bold: true,            // true = add, false/null = remove, undefined = leave unchanged
    italic: true,
    underline: "single",   // "single", "double", "wave", "dash", etc. or null to remove
    strikethrough: false,
    fontSize: 28,          // in half-points (28 = 14pt); null to remove
    fontFamily: "Arial",   // sets w:rFonts w:ascii + w:hAnsi; null to remove
    color: "FF0000",       // hex color; null to remove
    highlight: "yellow",   // "yellow", "green", "cyan", etc.; null to remove
  },
}
```

Properties not mentioned in `formatting` are left unchanged on the run. This means you can add bold without affecting an existing color, or remove underline without touching font size.

When `find` is provided, runs are split to isolate exactly the matched text, and formatting is applied only to those runs. When `find` is omitted, formatting is applied to every run in the paragraph.

## `apply_style`

Re-point a paragraph or substring to a pre-existing style defined in the document's `styles.xml`. This is the equivalent of clicking a style in Word's ribbon -- it never creates or modifies style definitions.

**Paragraph style** (no `find`): sets `w:pPr > w:pStyle`. The style must be type `"paragraph"`.

```ts
{
  type: "apply_style",
  target: "p3",
  style: "Heading1",      // style ID from styles.xml
}
```

**Character style** (with `find`): isolates matched runs and sets `w:rPr > w:rStyle`. The style must be type `"character"`.

```ts
{
  type: "apply_style",
  target: "p1",
  find: "important term",
  style: "Strong",        // character style ID
  occurrence: 1,
}
```

Available styles are listed in the markdown projection under "Available Styles" and in the JSON projection's `styles` array. Use `doc.getStyles()` to inspect them programmatically.

## `add_header`

Add a header to the document's last section. Creates the header XML part, relationship, and content type entry automatically.

```ts
{
  type: "add_header",
  variant: "default",     // "default" (all/odd pages), "first" (first page only), "even" (even pages)
  paragraphs: ["CONFIDENTIAL", "Page {{PAGE}}"],
}
```

Paragraph text supports `{{FIELD}}` placeholders: `{{PAGE}}`, `{{NUMPAGES}}`, `{{DATE}}`, `{{TIME}}`, `{{FILENAME}}`.

**Variant behavior:**
- `"default"` — applies to all pages (or odd pages when even/odd mode is active).
- `"first"` — applies to the first page only. Automatically adds `w:titlePg` to the section properties.
- `"even"` — applies to even pages. Automatically adds `<w:evenAndOddHeaders/>` to `word/settings.xml` so Word honours the even-page reference.

Headers and footers can be added to documents created via `Docxtor.create()` — the required `document.xml.rels` is initialized on-demand.

## `add_footer`

Add a footer to the document's last section. Same options as `add_header`.

```ts
{
  type: "add_footer",
  variant: "default",
  paragraphs: ["Page {{PAGE}} of {{NUMPAGES}}"],
}
```

## `remove_header`

Remove a header from the document's last section. Cleans up the relationship, content type entry, and the XML part from the archive.

```ts
{
  type: "remove_header",
  variant: "default",     // "default", "first", or "even"
}
```

## `remove_footer`

Remove a footer from the document's last section. Cleans up the relationship, content type entry, and the XML part from the archive.

```ts
{
  type: "remove_footer",
  variant: "default",
}
```

## `add_list`

Create a new list (bullet, ordered, or multilevel) in the document body or a header/footer. Creates the numbering definition in `word/numbering.xml` automatically.

```ts
{
  type: "add_list",
  listType: "bullet",             // "bullet", "ordered", or "multilevel"
  items: ["First item", "Second item", "Third item"],
}
```

Items can specify individual nesting levels:

```ts
{
  type: "add_list",
  listType: "ordered",
  items: [
    { text: "Top-level item", level: 0 },
    { text: "Sub-item", level: 1 },
    { text: "Another top-level", level: 0 },
  ],
}
```

Use `afterId` to insert the list after a specific element, or `container` to add it to a header/footer:

```ts
{
  type: "add_list",
  listType: "bullet",
  items: ["Item A", "Item B"],
  afterId: "p2",                 // insert after paragraph p2
}

{
  type: "add_list",
  listType: "ordered",
  items: ["Step 1", "Step 2"],
  container: { type: "footer", variant: "default" },
}
```

To reuse an existing numbering definition (e.g., to continue a list sequence), pass `numId`:

```ts
{
  type: "add_list",
  listType: "bullet",
  numId: "3",                    // reuse existing numId from numbering.xml
  items: ["Continuation item"],
}
```

The `numId` is validated against `numbering.xml` — if the ID doesn't exist, the patch is rejected.

## `add_list_item`

Add a new item to an existing list, positioned before or after a target list paragraph.

```ts
{
  type: "add_list_item",
  target: "p3",                  // must be an existing list paragraph
  position: "after",             // "before" or "after"
  text: "New item text",
  level: 1,                     // optional; defaults to the target's level
}
```

The new item inherits the `numId` from the target paragraph. Works correctly for paragraphs in table cells and headers/footers.

## `remove_list_item`

Remove a list item paragraph entirely (or mark it as deleted with revision tracking).

```ts
{
  type: "remove_list_item",
  target: "p3",                  // must be a list paragraph
}
```

With revision tracking, the paragraph's runs are wrapped in `w:del` (using proper `w:delText`) and the paragraph properties get a `w:pPrChange` record. Text in the batch author's own unaccepted insertion is removed outright; another author's insertion stays, with the `w:del` nested inside it, as for `delete_paragraph`.

## `convert_to_list`

Convert one or more existing plain paragraphs into a list by adding `w:numPr` to their `w:pPr`.

```ts
{
  type: "convert_to_list",
  targets: ["p2", "p3", "p4"],   // paragraph IDs to convert
  listType: "bullet",            // "bullet", "ordered", or "multilevel"
  level: 0,                     // optional; default 0
}
```

All targeted paragraphs share the same numbering definition.

## `remove_list`

Remove list formatting from one or more paragraphs, converting them back to plain paragraphs.

```ts
{
  type: "remove_list",
  targets: ["p2", "p3", "p4"],
}
```

## `set_list_properties`

Change the level or list type of an existing list paragraph.

```ts
{
  type: "set_list_properties",
  target: "p3",
  level: 2,                     // optional; change indentation level
  listType: "ordered",          // optional; switch list type (creates new numbering definition)
}
```
