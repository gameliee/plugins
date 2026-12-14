# office

Reads rows from local XLSX and CSV files, creates new XLSX workbooks, fills
`{{placeholder}}` text in a DOCX template, and builds a draft quotation of one
or several products from a customer name, a list of items and a price list. Everything happens on files in the session's
workspace. The plugin never sends email and never writes to any remote service.

| Tool | What it does |
| --- | --- |
| `read_rows` | Returns up to 5,000 rows from an `.xlsx` or UTF-8 `.csv`. Formula cells are marked, not calculated. For `.xlsx` it also returns `sheets`, the worksheet names in workbook order, with `hidden: true` on hidden ones. |
| `write_xlsx` | Creates a new `.xlsx` from rows. Text stays text, even if it starts with `=`. A first row of text becomes a dark, frozen heading row; numbers get thousands separators and columns fit their contents. |
| `fill_docx` | Replaces `{{name}}` placeholders in a `.docx` and saves a new file. A line break (`\n`) in a value becomes a line break in Word; other control characters are refused. |
| `docx_fields` | Read-only. Lists the `{{placeholders}}` of a `.docx` template, so the agent knows which values to ask for: `fields` (outside the item row) and, when a table row holds item placeholders, `item_fields`. Names appear once, in the order first seen in the body, then headers and footers. It refuses the same broken templates `fill_docx` refuses. |
| `quotation` | Takes a customer name and 1 to 50 items (SKU and quantity), finds each exact SKU in a price list, fills a `.docx` template with one table row per item and writes a draft reply (`.txt`) from a reply template (`.txt`). |

`read_rows` reads the first visible worksheet unless you name a `sheet`. Chart
sheets are never chosen by default, and naming one says it is a chart, not a
table. A wrong sheet name is answered with the list of sheets.

## Local setup

```bash
agentd plugin add ./plugins/office
```

The plugin needs the workspace write permission (declared in `plugin.json`).
Its dependencies are bundled into `dev.openagentd/_deps.js`; to rebuild after
changing them, run `bun install` and `bun run bundle` in this folder.

Tests: `node --test test/*.test.mjs` in this folder, or `make test` at the repo
root.

## Quotation demo

Files in `demo/`:

- `prices.xlsx` (sheet `Prices`) and `prices.csv`: the price list (`sku`, `product`, `price_vnd`) for the fictional Example Lighting Co. They hold the same prices, except that `prices.xlsx` has an extra row, `DEN-03`, whose price is a formula. `prices.csv` does not have it. A quotation that includes `DEN-03` is refused.
- `template.docx`: the quotation template. Its table has a heading row and one item row with `{{sku}}`, `{{product}}`, `{{quantity}}`, `{{unit_price}}` and `{{amount}}`. `{{customer}}` and `{{total}}` are outside the table.
- `reply-template.txt`: the reply letter. The line that starts with `- {{product}}` is repeated for each item.
- `generate.py`: regenerates the files above.

Copy the files you need into a workspace and ask the agent, for example:

> Sample Trading Ltd asks for 12 of DEN-01, 5 of DEN-02 and 1 of DEN-010.
> Make a quotation using prices.xlsx and template.docx, and write the reply from
> reply-template.txt. Save the quotation as quotation.docx and the reply as
> reply.txt.

The agent reads the customer's email itself, then calls `quotation` with the
customer name, the items and those paths. If the email is unclear about a SKU or
a quantity, it asks you instead of guessing. You get `quotation.docx` and
`reply.txt`. Open both and check the customer, SKUs, quantities and the amounts
before tax. Nothing is sent. Prices are only ever read from the price list.

`docx_fields` returns, for example,
`{"fields": ["customer", "total"], "item_fields": ["sku", "product", "quantity", "unit_price", "amount"]}`.
A row counts as the item row when it holds `sku`, `product`, `quantity`,
`unit_price` or `amount`; `item_fields` is left out when there is no such row.
Every placeholder of a template is in `fields` plus `item_fields`. An item name
outside a table row is listed in `fields` here, though `quotation` would refuse
it.

Your own price list can keep its headings. Name the columns when you ask,
for example "the SKU is in Item code, the name in Description and the price in
Unit price (VND)". The agent passes them as `sku_column`, `product_column` and
`price_column`; without them the columns must be called `sku`, `product` and
`price_vnd`. A heading must appear once in the first row. Spaces at its ends
and the way an accent is stored are ignored; letters and capitals must match.
When the headings are not the defaults, the agent always confirms the SKU,
product and before-tax price columns with you before it calls `quotation`, and
it never uses a column whose heading says the price includes tax.

An XLSX price list with more than one visible worksheet is refused until you
say which sheet holds the approved prices; the message lists the visible sheet
names. Hidden sheets and chart sheets do not count. CSV files and workbooks
with one visible worksheet need no `sheet`.

`quotation` takes:

- `customer`: the customer's name, one line of 1 to 120 characters, with no
  control or hidden characters. Spaces at the ends are ignored.
- `items`: 1 to 50 entries, each `{ "sku": "DEN-01", "quantity": 12 }`. A `sku`
  is one code of letters, digits, dots, dashes or underscores. A `quantity` is a
  positive whole number. The same SKU may not appear twice ("DEN-01 is listed
  twice; combine the quantities."). The quotation lists the items in the order
  given.

Fields the tool computes: for each item `sku`, `product`, `quantity`,
`unit_price` and `amount` (quantity times unit price); once, `customer`,
`total` (the sum of the amounts) and `item_count`. Amounts use commas
(`425,000`). The total must stay an exact whole number.

The DOCX template must include `{{customer}}` and `{{total}}` outside the item
row, and may use `{{item_count}}`. Put the item placeholders (`{{sku}}`,
`{{product}}`, `{{quantity}}`, `{{unit_price}}`, `{{amount}}`) in one table row.
That row is repeated once per item, in order, and each copy is filled with that
item's values. Other rows, such as a heading row, appear once. A document can
have only one such row, and an item placeholder outside a table row is refused.
A `{{customer}}` or other non-item placeholder inside the item row gets its one
value in every copy. `fill_docx` is stricter and does not repeat rows: every
field you give it must appear in the template.

The reply template is plain text. `{{name}}` is replaced by a field. A line
with an item placeholder is repeated once per item. The template must include
`{{customer}}` and `{{total}}` on lines without item placeholders. It is refused
if it names an unknown field, has a stray or malformed `{{` or `}}`, or is over
20,000 characters.

Each item needs one exact SKU, a positive whole quantity and a price as whole
VND before tax. The SKU in the price list may have spaces at its ends, but its
letters and capitals must match. If another row has the same code apart from
capitals or spaces, the tool refuses and names the rows (as numbered in Excel),
so one approved price is kept. The tool stops, and writes nothing, when the SKU
of any item is missing or appears twice in the price list, the customer, items,
reply template or DOCX template break these rules, when the price is missing or not a whole number, or when
the price cell is a formula.

## What is preserved and what is not

Preserved:

- Original files. Inputs are only read, never changed.
- In a DOCX: styles, images, headers, footers and the rest of the document.
  Placeholders in paragraphs, table cells, headers and footers are filled,
  including ones that Word split across several runs. Each filled value keeps
  the formatting of the placeholder's first characters. Non-English text, such as Vietnamese, works.

Not preserved or not supported:

- `write_xlsx` makes a plain workbook: values only, no formatting, one sheet.
  It does not edit an existing workbook.
- Formulas are never calculated and macros never run. Formula cells are
  reported as formulas, not as values.
- Placeholders in footnotes, endnotes and comments are not filled. A template
  with one there is refused, so a quotation never goes out half-filled. The
  same goes for the document properties (File > Info > Properties in Word) and
  for data linked to a content control.
- A placeholder with a tab, line break, special hyphen, symbol or picture
  inside it is refused. Retype it as plain text.
- Protected templates (editing restrictions), signed documents, tracked changes
  around a placeholder and embedded documents (`altChunk`) are refused. Remove
  the protection or accept the changes in Word, save a copy and try again.
- Other formats (`.xlsm`, `.doc`, `.pdf`, PowerPoint) are refused.

## Limits

- Paths must be relative to the workspace: no absolute paths, `..`, backslashes
  or empty parts.
- File types are checked by extension: `.xlsx`, `.csv`, `.docx`, `.txt`.
- At most 10 MiB per input file, and at most 5,000 rows per read. Empty rows at
  the end of a sheet are not counted and not returned.
- A number in a spreadsheet with more than 15 digits before the decimal point is
  refused. Store long codes as text.
- Output goes only to new files. If the output exists, the tool refuses.

## Errors and recovery

Every tool checks all paths and refuses to continue if an output already
exists, before it does any work. It checks again just before each write. If
anything fails, nothing is written. The one exception: `quotation` writes the
document first and the reply second. If the reply cannot be saved, the message
says the document was saved; choose a new reply name and run it again with a new
document name, or write the reply by hand.

- "already exists": choose a new output name. Nothing was changed.
- "Choose a path inside this workspace": use a relative path with `/`.
- Size or row errors: select fewer rows with `start` and `count`, or use a
  smaller file.
- Reply template errors: fix the text file as the message says, then retry.
- SKU or price errors: fix the price list or the items, then retry. The message names the SKU.
