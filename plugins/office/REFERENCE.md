# office reference

The full description of the `office` plugin: every tool, option, rule and limit. For what the plugin does, how to install it and the rules to know first, see [README.md](README.md).

Reads rows from local XLSX and CSV files, reads the text and chart data of DOCX documents and the text and chart data of PPTX presentations, creates new XLSX workbooks, DOCX documents and PPTX decks, fills
`{{placeholder}}` text in DOCX and PPTX templates, and builds a draft quotation of one
or several products from a customer name, a list of items and a price list. Everything happens on files in the session's
workspace. The plugin never sends email and never writes to any remote service.

## Tools

| Tool | What it does |
| --- | --- |
| `read_rows` | Returns up to 5,000 rows from an `.xlsx` or `.csv`. A CSV is read as UTF-8; one saved by Excel on Windows in a code page needs `encoding` (see [Reading rows](#reading-rows)). A formula cell comes back as `{"formula": "SUM(C2:C4)"}`, with `"value"` (the result stored in the file, which `write_xlsx` and Excel both save) when the file has one; nothing is calculated. A date cell comes back as `YYYY-MM-DD` text (with a time, `YYYY-MM-DDThh:mm:ss`; a time alone, `hh:mm:ss`). For `.xlsx` it also returns `sheets`, the worksheet names in workbook order, with `hidden: true` on hidden ones. |
| `summarize_rows` | Read-only. Totals, counts and groups over every row of an `.xlsx` or `.csv`, so a large export needs neither code nor its rows in the conversation (see [Totals and groups over a large sheet](#totals-and-groups-over-a-large-sheet)). |
| `read_pptx` | Read-only. Returns the text and charts of a `.pptx` as `slides` in presentation order (the order of `ppt/presentation.xml`, not of the file names), each `{slide, title?, text, notes?, charts?}` with `hidden: true` on a hidden slide. `title` is the title placeholder; `text` has one line per paragraph in shape order (shapes in a group included), a line break as `\n` and each table row as one line with its cells joined by ` | `; `notes` are the speaker notes. `charts` is on a slide that has some, in the order on the slide (group shapes included): each `{title?, series: [{name?, categories, values}]}`, read from the values cached in the chart part (what PowerPoint shows; the embedded workbook is never opened). `categories` are strings, so a date category keeps the serial number the file stores; `values` are numbers, `null` for a point the chart does not have; a chart with multi-level categories gives the innermost level. A chart part that is missing or damaged is left out. Text that only comes from the slide layout or master is not included. No pictures, comments or formatting. Text and chart data together are cut at 200,000 characters, with `"truncated": true`; a chart that does not fit and later slides are left out. Use it to summarise a deck or pull numbers out of it. |
| `write_xlsx` | Creates a new `.xlsx` with 1 to 20 sheets, each `{name, rows, formats?}`. Text stays text, even if it starts with `=`. A first row of text becomes a dark, frozen heading row with filter buttons; numbers get thousands separators and columns fit their contents. Cells can be formulas and columns can have formats (see [Writing a workbook](#writing-a-workbook)). |
| `write_docx` | Creates a new `.docx` from `blocks`, with no template: `heading` (level 1 to 3), `paragraph` (`\n` is a line break), `bullets`, `numbered` (each list starts at 1) and `table` (`header`, `rows` and an optional bold `footer` row such as a total, all of text or numbers; a short row is padded, a longer one refused; numbers and text like `"520,000,000"` are right-aligned, numbers written as given). A4, Arial, Word's Heading 1 to 3 styles, and a bold shaded table header row that repeats on each page. No other formatting and no images. |
| `fill_docx` | Replaces `{{name}}` placeholders in a `.docx` and saves a new file (see [Placeholder names](#placeholder-names)). A value may be text or a number. A line break (`\n`) in a value becomes a line break in Word; other control characters are refused. With `rows`, one table row is repeated for a list (see [Repeating a table row](#repeating-a-table-row)). |
| `write_pptx` | Creates a new `.pptx` deck from `slides`, with no template (see [Writing a deck](#writing-a-deck)): each slide has a `title` and at most one of `bullets`, a `table` or a `chart` (bar, column, line or pie), with optional `notes`. A slide with none of the three, and an optional `subtitle`, is a title slide. 16:9, Arial, dark text on white with one accent colour; the font shrinks to fit. Use `fill_pptx` when the user has a template. |
| `fill_pptx` | Takes a `.pptx` `template`, a new `.pptx` `output` and `values` (name to text or number), replaces the `{{name}}` placeholders in slide text, table cells, group shapes and speaker notes, and saves a new file; an existing `output` is refused. The same names, values and refusals as `fill_docx` (see [Placeholder names](#placeholder-names)): every placeholder needs a value and every value a placeholder, and the message names the ones that do not match. A placeholder split across runs still works and takes the formatting of the run where it starts; a `\n` in a value becomes a line break (`a:br`) with that formatting. Slide layouts and masters are left as they are, and every other part is copied unchanged. A placeholder in a place the tool does not fill (alt text, a link address, a chart, a date field) is refused, as is a signed deck. Rows are not repeated. `read_pptx` shows where the fields are. A placeholder name has at most 64 characters. |
| `read_docx` | Read-only. Returns the text and charts of a `.docx` as `parts` of `{part, text, charts?}`: the body, then each header and footer (empty ones left out). One line per paragraph, a line break as `\n`, a tab as `\t`, each table row as one line with its cells joined by ` | `, and `{{placeholders}}` as written even when Word split them across runs. `text` is the document with every tracked change accepted. A part that shows charts also has `charts`, in document order: each `{title?, series: [{name?, categories, values}]}`, read from the values cached in the chart part (what Word shows; the embedded workbook is never opened), with the same rules as `read_pptx`: `categories` are strings, `values` are numbers or `null`, and a chart part that is missing or damaged is left out. A chart in a deleted run or in a fallback copy is not read. A part that has tracked changes also has `changes`, in document order: `{kind: "inserted" | "deleted", text, author?, date?, paragraph}`, one per `w:ins` or `w:del` element (a move is a deletion and an insertion; formatting changes are not listed), with `paragraph` the line of `text` it sits in (the row, in a table). A part whose text is all deleted is still listed, with empty `text`. When `word/comments.xml` has comments the result has `comments`: `{author?, date?, text, on?}` in document order, with `on` the body text between the comment's range markers (cut at 500 characters); replies are separate comments. The agent is told to report pending changes and comments to the user. No formatting, pictures or footnotes. Text, chart data, changes and comments together are cut at 200,000 characters, with `"truncated": true` (kept in that order: the text, then the charts, then the changes, then the comments; the first chart, change or comment that does not fit and all after it are left out). Use it to review a draft, to pull numbers out of a report, to see where a template's fields sit and to check a filled file. |
| `docx_fields` | Read-only. Takes the template `path` and lists the `{{placeholders}}` of a `.docx` template, so the agent knows which values to ask for: `fields` (outside the item row) and, when a table row holds item placeholders, `item_fields`. `row_fields` lists, for each table row that holds placeholders, the names in that row (left out when no row does), so you can see which row could repeat. Names appear once, in the order first seen in the body, then headers and footers. It refuses the same broken templates `fill_docx` refuses. |
| `quotation` | Takes a customer name and 1 to 50 items (SKU and quantity), finds each exact SKU in a price list, fills a `.docx` template with one table row per item and, when a reply template (`.txt`) and a `reply` path are given together, writes a draft reply (`.txt`) from it. Without them only the document is written and the result is `{output}`. |

## Reading rows

`read_rows` reads the first visible worksheet unless you name a `sheet`. Chart
sheets are never chosen by default, and naming one says it is a chart, not a
table. A wrong sheet name is answered with the list of sheets.

A CSV saved by Excel on Windows is often not UTF-8. `read_rows` then says the
file is not UTF-8; read it again with `encoding` set to `"windows-1258"` for
Vietnamese or `"windows-1252"` for Western European languages, and check that
accented letters look right. The default is `"utf-8"`, and `encoding` applies
to `.csv` files only (it is an error for an `.xlsx`). Text read as
`windows-1258` is returned in composed form (NFC), like names elsewhere in the
plugin. A byte the code page leaves undefined is refused.

## Files that cannot be opened

An `.xlsx`, `.docx` or `.pptx` that cannot be opened is answered by what its bytes show:
a file that is cut off (an interrupted download or copy), a password-protected
file or an old-format file renamed (Excel, Word and PowerPoint store both in the same
older container), or anything else that is not a readable Office file. Each
message says what to do.

## DOCX and PPTX markup

In a `.docx` or `.pptx`, elements are matched by namespace and local name, as
Word and PowerPoint do, not by the prefix a file uses: text under `x:p`, `x:r`
and `x:t` bound to the Word namespace is read and filled, and a `w:` bound to
some other namespace is not Word text. Both the transitional and the strict
namespaces are read. Where a file has an `mc:AlternateContent`, the reading
tools show the first `mc:Choice` whose `Requires` namespaces Word 2010 or later
understands (wordprocessingShape, wordml 2010 and 2012 and so on), else the
`mc:Fallback`, and a fill fills every copy. A prefix the file does not declare is
refused as damaged XML, as Word does. Worksheets (`.xlsx`) still match elements
by local name.

## Quotation demo

Files in `demo/`:

- `prices.xlsx` (sheet `Prices`) and `prices.csv`: the price list (`sku`, `product`, `price_vnd`) for the fictional Example Lighting Co. They hold the same prices, except that `prices.xlsx` has an extra row, `DEN-03`, whose price is a formula. `prices.csv` does not have it. A quotation that includes `DEN-03` is refused.
- `template.docx`: the quotation template. Its table has a heading row and one item row with `{{sku}}`, `{{product}}`, `{{quantity}}`, `{{unit_price}}` and `{{amount}}`. `{{customer}}` and `{{total}}` are outside the table, and `{{currency}}` names the currency.
- `reply-template.txt`: the reply letter. The line that starts with `- {{product}}` is repeated for each item, and `{{currency}}` names the currency.
- `generate.py`: regenerates the files above.

Copy the files you need into a workspace and ask the agent, for example:

> Sample Trading Ltd asks for 12 of DEN-01, 5 of DEN-02 and 1 of DEN-010.
> The prices are in VND. Make a quotation using prices.xlsx and template.docx,
> and write the reply from reply-template.txt. Save the quotation as
> quotation.docx and the reply as reply.txt.

The agent reads the customer's email itself, then calls `quotation` with the
customer name, the items, those paths and the currency (`VND`; the demo
templates use `{{currency}}`, so a quotation without a `currency` is refused). If the email is unclear about a SKU or
a quantity, it asks you instead of guessing. You get `quotation.docx` and
`reply.txt`. Open both and check the customer, SKUs, quantities and the amounts
before tax. Nothing is sent. Prices are only ever read from the price list.

## Repeating a table row

`fill_docx` takes an optional `rows`: 1 to 1,000 objects, each mapping
placeholder names to text or a number. Every object has the same names; if one
differs, the message names the first row that does. The one table row of the
template that holds any of those names is repeated once per object, in order,
and each copy is filled from its object. Other rows, such as the heading row, and
everything outside the table, such as a total, appear once and are filled from
`fields`. A `fields` placeholder inside the repeated row gets its one value in
every copy. A name is in `fields` or in `rows`, not both. The rules for names
and values are those of `fields`, and every row name needs a placeholder in the
template, or the fill is refused like an unused field. So is a row name outside
a table row, and a template with two different table rows that hold row names.
Without `rows`, nothing is repeated. For example, an invoice with the table row
`{{No}} | {{Description}} | {{Qty}} | {{Amount}}` and `{{total}}` below it:

```json
{"fields": {"total": "5,000"},
 "rows": [{"No": 1, "Description": "Lamp", "Qty": 2, "Amount": "2,000"},
          {"No": 2, "Description": "Fan", "Qty": 1, "Amount": "3,000"}]}
```

Run `docx_fields` first: `row_fields` is `[["No", "Description", "Qty", "Amount"]]`
here, and the names of the row to repeat go in `rows`.

## Placeholder names

A placeholder is `{{`, a name and `}}`, written as people type it. A name is one
or more letters or digits (letters from any language, accents included), with single
spaces, `_` or `-` between them, in at most 64 characters: `{{Date}}`, `{{contact name}}`, `{{Order_ID}}`,
`{{ship_date}}`, `{{part-no}}`. Spaces just inside the braces are ignored:
`{{ Date }}` is the name `Date`. The key in `fields` is the name as written
there, capitals included; `Date` and `date` are different fields and are not
merged. How an accent is stored does not matter: `ê` as one character or as `e` plus a combining mark is the same name, and `docx_fields` lists the one-character form. Two keys that differ only in that are refused. A placeholder split across runs by Word still works, spaces included.
`docx_fields` lists names in this form, and `fill_docx` accepts keys of this
form only. `fill_pptx` takes the same names in `values`; a message there says
`slide 3` or `the notes of slide 3` where `fill_docx` says the body, a header or a footer.

A message that lists names, headings or sheet names shows at most 10, each cut at
60 characters, then "and N more".

Anything else between `{{` and `}}` (for example `{{contact.name}}` or `{{}}`),
an unclosed `{{` and a stray `}}` are refused. The message quotes the text, up
to 40 characters, and says whether it is in the body, a header or a footer:
`The placeholder "{{contact.name}}" in the body is not a valid name. Use letters, digits, spaces, _ or -, such as {{contact_name}}.`

`quotation` uses the same rule, and its reserved names are lowercase:
`{{ total }}` counts as `total`, `{{Total}}` does not. The same goes for the
reply template.

`docx_fields` returns, for example,
`{"fields": ["customer", "total"], "item_fields": ["sku", "product", "quantity", "unit_price", "amount"], "row_fields": [["sku", "product", "quantity", "unit_price", "amount"]]}`.
A row counts as the item row when it holds `sku`, `product`, `quantity`,
`unit_price` or `amount`; `item_fields` is left out when there is no such row.
Every placeholder of a template is in `fields` plus `item_fields`. An item name
outside a table row is listed in `fields` here, though `quotation` would refuse
it.

## Quotation

Your own price list can keep its headings. Name the columns when you ask,
for example "the SKU is in Item code, the name in Description and the price in
Unit price". The agent passes them as `sku_column`, `product_column` and
`price_column`; without them the columns must be called `sku`, `product` and
`price_vnd`. A heading must appear once in the first row. Spaces at its ends
and the way an accent is stored are ignored; letters and capitals must match.
When the headings are not the defaults, the agent uses the SKU, product and
before-tax price columns when exactly one column of each is clearly the right
one by its heading, and names them in its reply so you can check. If several
columns could fit or the headings are unclear, it asks you before it calls
`quotation`. It never uses a column whose heading says the price includes tax.

An XLSX price list with more than one visible worksheet is refused by the tool
until a `sheet` is given; the message lists the visible sheet names. The agent
passes the sheet itself when exactly one visible worksheet is clearly the
approved or current price list by its name (for example "Prices 2026
(approved)" next to "Prices 2025") and names it in its reply; otherwise it asks
you. Hidden sheets and chart sheets do not count. CSV files and workbooks with
one visible worksheet need no `sheet`.

`quotation` takes:

- `customer`: the customer's name, one line of 1 to 120 characters, with no
  control or hidden characters. Spaces at the ends are ignored.
- `items`: 1 to 50 entries, each `{ "sku": "DEN-01", "quantity": 12 }`. A `sku`
  is one code of letters, digits, dots, dashes or underscores. A `quantity` is a
  positive whole number. The same SKU may not appear twice ("DEN-01 is listed
  twice; combine the quantities."). The quotation lists the items in the order
  given.
- `reply_template` and `reply` (optional, together): the path of a `.txt` reply
  letter and the path of the new draft reply. Giving one without the other is
  refused. Without them, only the Word document is written and the result is
  `{"output": ...}`.
- `currency` (optional): text of 1 to 10 characters, such as `VND`, `USD` or
  `€`. It is the placeholder `{{currency}}` in both templates, which need not
  use it.
- `number_format` (optional): `"1,234.56"` (the default: a comma between
  thousands, a point before decimals) or `"1.234,56"` (a point between
  thousands, a comma before decimals), for every amount.
- `tax_rate` (optional): a percentage from 0 to 100 with up to 2 decimals, such
  as `10` or `8`. It adds `{{tax}}` and `{{total_with_tax}}`; `{{total}}` stays
  the total before tax.

Fields the tool computes: for each item `sku`, `product`, `quantity`,
`unit_price` and `amount` (quantity times unit price); once, `customer`,
`total` (the sum of the amounts) and `item_count`, and `currency`, `tax` and
`total_with_tax` when their option is given. Prices are whole numbers or have
up to 2 decimals (`12.5` and `12.50` are the same price). Amounts and the total
are added in whole hundredths, never as floating-point numbers, so `12.50` times
3 is exactly `37.50`. When any quoted price has cents, every amount shows 2
decimals (`10.00`, `2.50`); otherwise none (`425,000`). `tax` is the total
times the rate, rounded half up to the decimals shown (a whole unit when none
are shown), and `total_with_tax` is the total plus it. Using `{{tax}}` or
`{{total_with_tax}}` without `tax_rate`, or `{{currency}}` without `currency`,
is refused, naming the option to give. The total, and the total with tax, must
stay an exact number.

The DOCX template must include `{{customer}}` and `{{total}}` outside the item
row, and may use `{{item_count}}`, `{{currency}}`, `{{tax}}` and
`{{total_with_tax}}`. Put the item placeholders (`{{sku}}`,
`{{product}}`, `{{quantity}}`, `{{unit_price}}`, `{{amount}}`) in one table row.
That row is repeated once per item, in order, and each copy is filled with that
item's values. Other rows, such as a heading row, appear once. A document can
have only one such row, and an item placeholder outside a table row is refused.
A `{{customer}}` or other non-item placeholder inside the item row gets its one
value in every copy. `fill_docx` is stricter: every field you give it must
appear in the template, and it repeats a row only for `rows`.

The reply template (optional) is plain text. `{{name}}` is replaced by a field. A line
with an item placeholder is repeated once per item. The template must include
`{{customer}}` and `{{total}}` on lines without item placeholders. It is refused
if it names an unknown field, has a stray, unclosed or invalid `{{ }}`, or is over
20,000 characters.

Each item needs one exact SKU, a positive whole quantity and a before-tax price
in the price list. The SKU in the price list may have spaces at its ends, but its
letters and capitals must match. If another row has the same code apart from
capitals or spaces, the tool refuses and names the rows (as numbered in Excel),
so one approved price is kept. The tool stops, and writes nothing, when the SKU
of any item is missing or appears twice in the price list, the customer, items,
reply template or DOCX template break these rules, when the price is missing, not positive or has more than 2 decimals, or when
the price cell is a formula.

## Totals and groups over a large sheet

`summarize_rows` reads the whole sheet (not just 5,000 rows; the 10 MiB file
limit still applies) and returns only the results. `header_row` (default 1) is
the row with the headings, and the data starts on the next row. `where` has up
to 10 conditions that must all hold (`=`, `<>`, `>`, `>=`, `<`, `<=`,
`contains`, `empty`, `not_empty`), `group_by` up to 3 headings and `values` 1
to 10 of `count`, `count_distinct`, `sum`, `average`, `min` and `max`. Text compares ignoring
case, composed as NFC; numbers compare as numbers; dates compare as the
`YYYY-MM-DD` text `read_rows` returns. A heading is matched exactly after
trimming; an unknown or repeated heading is refused with the list of headings.

`count_distinct` (with a `column`) is the number of distinct non-empty values of
that column in each group, compared as read: text exactly (so `A1` and `a1`, or
a trailing space, are different values), numbers by value, and the number `7`
differs from the text `"7"`. Compare `count` with `count_distinct` of an ID column
to find duplicates, with no need to group by the ID. It remembers each distinct
value, so it is refused past 100,000 distinct values in one call (across all
groups and all `count_distinct` values) instead of giving a wrong number; narrow
the rows with `where`.

`min` and `max` work on dates too. When every non-empty cell of the column (in
the matched rows) is a date, a real Excel date cell or text in exactly the form
`YYYY-MM-DD` or `YYYY-MM-DDThh:mm:ss`, they return the earliest and latest as
that text and nothing is skipped. When the column mixes dates with numbers or
other text, they read the numbers only and the dates are skipped, as before.
`sum` and `average` always skip dates.

Results are numbers as read. A number cell, text that is a plain number (`1250`,
`-3.5`, as in any CSV) and a formula cell with a stored numeric result are
added. Any other cell that is not empty, such as words, a date (for `sum`, `average`, and
`min` or `max` of a mixed column), `1,250` or a
formula with no stored result, is not added, and `skipped` says how many there
were for each value, so a total is never silently short. Whole numbers add
exactly; decimals are summed without drift and shown to 15 digits. Groups come in
order of first appearance, ignoring case, at most 5,000 (then
`"truncated": true`).

```json
{"path": "orders.xlsx", "where": [{"column": "date", "op": ">=", "value": "2026-01-01"}],
 "group_by": ["region"], "values": [{"op": "count"}, {"column": "amount", "op": "sum"}]}
```

```json
{"header_row": 1, "rows_read": 12000, "rows_matched": 9100,
 "groups": [{"key": ["North"], "values": [4100, 520000000]}, {"key": ["South"], "values": [5000, 610000000]}]}
```

## Writing a workbook

```json
{
  "output": "report.xlsx",
  "sheets": [
    { "name": "Orders",
      "rows": [["Order", "Date", "Product", "Qty", "Price", "VAT", "Total"],
               ["A-1", "2026-12-01", "Lamp", 2, 450000, {"formula": "D2*E2*0.1"}, {"formula": "D2*E2+F2"}]],
      "formats": ["text", "date", "text", "integer", "money", "money", "money"] },
    { "name": "Summary",
      "rows": [["Product", "Total"], ["Lamp", {"formula": "SUMIF(Orders!C2:C7,A2,Orders!G2:G7)"}]],
      "formats": [null, "money"] }
  ]
}
```

- Sheet names: unique, 1 to 31 characters, none of `[ ] : * ? / \`. At most 5,000
  rows and 100,000 cells across the workbook.
- `formats` has one entry per column: `text` (keeps codes such as `007` as
  text), `number` (`#,##0.00`), `integer` and `money` (`#,##0`, whole numbers
  only, no currency symbol), `percent` (give 0.1 for 10%; a fraction such as 0.025 shows as 2.5%, with up to two decimals), `date` (give
  `YYYY-MM-DD`; it is stored as a real date shown as `yyyy-mm-dd`), or `null`.
  Without `formats`, whole numbers show as `#,##0` and others as `#,##0.00`.
  A formula takes its column's format. The heading row is not formatted.
- A formula is `{"formula": "SUM(C2:C9)"}`, with or without a leading `=`.
  Only this is accepted: numbers, text in double quotes (up to 255
  characters), `TRUE`/`FALSE`, cell references and ranges (`A1`, `$A$1`,
  `A1:B9`, `A:A`), cells on another sheet of the same workbook (`Orders!A1`,
  `'Order list'!A1:A9`), the operators `+ - * / ^ & = <> < > <= >=` and `%`,
  parentheses, and the functions `SUM`, `SUMIF`, `SUMIFS`, `COUNT`, `COUNTA`,
  `COUNTIF`, `COUNTIFS`, `AVERAGE`, `AVERAGEIF`, `MIN`, `MAX`, `ROUND`,
  `ROUNDUP`, `ROUNDDOWN`, `ABS`, `IF`, `IFERROR`, `AND`, `OR`, `NOT`, up to
  2,000 characters. Anything else (such as `HYPERLINK`, `INDIRECT`, other
  workbooks, named ranges) is refused with the cell's name.
  A cell as `read_rows` returns it, `{"formula": "...", "value": 8}`, is
  accepted too, so rows can be written back as they were read; the `value` is
  ignored and the formula is calculated again. Dates read as `YYYY-MM-DD` text,
  which a `date` column takes back.
- Each formula is saved with its calculated result, so Quick Look, Mail and
  phone previews show the numbers and `read_rows` returns them as `value`. The
  workbook still asks Excel to calculate everything again when it opens, so
  Excel's own result is the one that counts. The plugin follows Excel's rules
  (an empty cell is 0 or `""`; `SUM`, `AVERAGE`, `MIN`, `MAX` and `COUNT` skip
  text and booleans in ranges; `ROUND` rounds half away from zero; text
  compares without regard to capitals) and stores a result only when it is
  sure to match. A formula that is circular, ends in an error that `IFERROR`
  does not catch (such as `#DIV/0!`), uses `*`, `?` or `~` in a `SUMIF` or
  `COUNTIF` criterion, or depends on something Excel may read differently
  (text that might be a decimal or a date, a sort order that depends on the
  language) is saved without a result, as are the formulas that use it; the
  tool does not say so, and `read_rows` shows no `value` for them. A workbook
  whose formulas need more than 2 million cell visits (one `SUMIF` per row
  over more than about 1,000 rows) is saved with no results at all: the plugin
  runtime stops a tool that computes for 5 s without a break.

## Writing a deck

`write_pptx` takes `output` (a new `.pptx`) and 1 to 100 `slides`:

```json
{
  "output": "review.pptx",
  "slides": [
    { "title": "Quarterly review", "subtitle": "Sales team", "notes": "Welcome.\nStart on time." },
    { "title": "Highlights", "bullets": ["Revenue up 12%", "Two new distributors"] },
    { "title": "Prices", "table": { "header": ["Item", "Qty", "Amount"], "rows": [["Lamp", 12, "1,800,000"], ["Desk", 2, "6,900,000"]], "footer": ["Total", 14, "8,700,000"] } },
    { "title": "Revenue", "chart": { "type": "column", "title": "Million VND", "categories": ["Q1", "Q2", "Q3"], "series": [{ "name": "North", "values": [120, 135, 150] }, { "name": "South", "values": [90, 100, null] }] } },
    { "title": "Thank you" }
  ]
}
```

- `title` is one line of up to 150 characters; `subtitle` one line of up to 200, only on a slide with no bullets, table or chart. A slide with only a title (and subtitle) uses the Title Slide layout, whether it is the first, a divider or the last.
- `bullets`: 1 to 30 lines of up to 300 characters, one level. Text is not formatted: a leading `- ` or spaces are written as they are.
- `table`: `header`, `rows` and an optional bold `footer` row, with the rules of `write_docx` tables except the size: up to 20 columns and 30 rows (the header and the footer are extra), cells of up to 200 characters. A short row is padded, a longer one refused; numbers and text such as `"520,000,000"` or `"12,75%"` are right-aligned. The header row is filled with the accent colour and the footer sits under a heavier line.
- `chart`: `type` (`bar` is horizontal, `column` vertical), an optional one-line `title`, 1 to 50 `categories` and 1 to 6 `series` of `{name, values}` with one number (or `null`) per category; a pie has exactly 1 series and shows percentages. Series use the theme's accent colours in order. The chart part stores the values it shows and points to an embedded workbook (`Sheet1`, categories in column A, one column per series), so PowerPoint's "Edit Data" works and Quick Look can draw it.
- `notes`: speaker notes of up to 10,000 characters, `\n` starting a new paragraph. A notes master is added only when a deck has notes.
- The deck is 16:9 with one slide master, three layouts (Title Slide, Title and Content, Title Only) and a theme whose fonts are Arial, which shows Vietnamese. There are no slide numbers, pictures or inline formatting.

Text is sized from an estimate of its width, not measured by a layout engine: the title shrinks from 32 pt to 20 pt (a title slide's from 44 pt to 24 pt), bullets from 28 pt to 16 pt in one column and, when that is not enough, 20 pt to 10 pt in two columns (a second text box beside the first), and a table from 18 pt to 6 pt, preferring a size at which no word breaks inside a cell. A slide whose text cannot fit at the smallest size is refused with a message to shorten it or put some on another slide. `read_pptx` on the result returns the titles, bullets (one line each), table rows, notes and chart series as written.

Checked with python-pptx (it opens the deck, lists the layouts, tables and chart data and saves it again) and Quick Look. Quick Look draws a table row at least 0.25 in high, so a table of more than about 20 rows runs past the bottom of the slide there; PowerPoint uses the row height the file gives. Quick Look also draws every pie as a single disc, even in a file made by PowerPoint. The deck has not been opened in PowerPoint itself.

## What is preserved and what is not

Preserved:

- Original files. Inputs are only read, never changed.
- In a DOCX: styles, images, headers, footers and the rest of the document.
  Placeholders in paragraphs, table cells, headers and footers are filled,
  including ones that Word split across several runs. Each filled value keeps
  the formatting of the placeholder's first characters. Non-English text, such as Vietnamese, works.

Not preserved or not supported:

- `write_docx` makes a plain document from the five block types: no bold or italic runs, links, images, page numbers, headers or footers, and it does not edit an existing file.
- `write_pptx` makes a plain deck: no pictures, shapes, inline formatting, animations, slide numbers or sections, one level of bullets, one bullet list, table or chart per slide, and it does not edit an existing deck.
- `write_xlsx` makes a plain workbook: formulas, number formats and a heading
  row, but no colours, charts or merged cells. It does not edit an existing
  workbook. A title row above the heading is not supported: the first row is
  the heading or the data.
- Macros never run, and `read_rows` does not calculate formulas: it reports a
  formula cell as its formula text plus the result stored in the file, if any
  (`write_xlsx` stores the results it can work out exactly; Excel stores its own).
  The stored result may be out of date if someone edited the file without recalculating. For a
  shared formula (Excel's fill-down) only the first cell has the text; the
  others come back with `"formula": ""` and their cached value.
- A fill copies every part it does not change as it is: comments, tracked
  changes outside the placeholders, the document properties (author, company,
  title) and the layouts of a deck all go into the new file. Check them before
  the file is sent.
- A fill refuses a template that carries active or remote content, because it
  would go into the new file: any relationship that points outside the file other
  than a link to an `http:`, `https:` or `mailto:` address, an OLE object,
  package, attached template, frame, subdocument or external link relationship,
  any part under an `embeddings/` folder, and, in a deck, a link action that runs
  a program or a macro or opens a
  file (`ppaction://program`, `ppaction://macro`, `ppaction://hlinkfile`). The
  message says what was found and to remove it in Word or PowerPoint and save a
  copy. One case is allowed: the `.xlsx` a chart links to with a `package`
  relationship from its own `charts/_rels/` file, which holds the chart's data
  for "Edit Data". So a template with charts, such as a deck from `write_pptx`,
  can be filled. The read tools still read such files.
- Placeholders in footnotes, endnotes and comments are not filled. A template
  with one there is refused, so a quotation never goes out half-filled. The
  same goes for the document properties (File > Info > Properties in Word) and
  for data linked to a content control.
- A placeholder with a tab, line break, special hyphen, symbol or picture
  inside it is refused. Retype it as plain text.
- Protected templates (editing restrictions), signed documents, tracked changes
  around a placeholder and embedded documents (`altChunk`) are refused. Remove
  the protection or accept the changes in Word, save a copy and try again.
- Other formats (`.xlsm`, `.pptm`, `.pdf`) are refused, and the message names
  the types the tool takes, such as `Choose a .xlsx or .csv file.` An old `.xls`
  (Excel 97–2003), `.doc` (Word 97–2003) or `.ppt` (PowerPoint 97–2003) file is refused with a note to open it
  in Excel or Numbers (Word or Pages, PowerPoint or Keynote), save it as `.xlsx` (`.docx`, `.pptx`) and choose
  that file.

## Limits

- Paths must be relative to the workspace: no absolute paths, `..`, backslashes
  or empty parts, no control or invisible characters, no `.git` or `.openagentd`
  folder, and at most 1,024 characters. Names are used in composed form (NFC).
- File types are checked by extension: `.xlsx`, `.csv`, `.docx`, `.pptx`, `.txt`.
- At most 10 MiB per input file, expanding to at most 16 MiB in all, and at most
  5,000 rows per `read_rows`
  (`summarize_rows` reads them all). The relationship lists and content types of an Office file
  (a few KiB in practice) may not exceed 8 MiB each. Empty rows at the end of a
  sheet are not counted and not returned.
- A number in a spreadsheet with more than 15 digits before the decimal point is
  refused. Store long codes as text.
- A CSV cell of more than 32,767 characters (Excel's own limit) is refused with a
  message. A number cell of more than 64 characters is not a valid number. A
  number format of more than 255 characters is not taken for a date format.
- A chart with more than 50 series, or more than 100,000 categories or values
  in all, is left out of `read_docx` and `read_pptx` like a damaged one.
  The text of a comment range is read up to 1,000 characters, at most 1,000
  ranges open at once and 10,000 in all.
- Output goes only to new files. If the output exists, the tool refuses.
  The agent is also told never to replace, overwrite, move or rename over an
  existing file by other means, shell included. To update a file, it writes the
  result to a new file beside it (for example `prices-updated.xlsx`), says which
  file holds the result, and leaves the original unchanged.
- Do not run two writers on the same folder at the same time. The plugin checks
  that an output does not exist just before it writes, but the host has no
  exclusive create, so a file another program creates in between can be replaced.

## Errors and recovery

Every tool checks all paths and refuses to continue if an output already
exists, before it does any work. It checks again just before each write. If
anything fails, nothing is written. The one exception: `quotation` writes the
document first and the reply second. If the reply cannot be saved, the message
says the document was saved and why in plain words (the message of the machine
is not repeated, as it can hold folder names); choose a new reply name and run it
again with a new document name, or write the reply by hand.

- "already exists": choose a new output name. Nothing was changed.
- "Choose a path inside this workspace": use a relative path with `/`.
- Size or row errors: select fewer rows with `start` and `count`, or use a
  smaller file.
- Reply template errors: fix the text file as the message says, then retry.
- SKU or price errors: fix the price list or the items, then retry. The message names the SKU.
