# office

Reads local XLSX and CSV files (rows, totals, counts and groups), the text and
chart data of DOCX and PPTX files, and creates new XLSX, DOCX and PPTX files.
It fills `{{placeholder}}` text in DOCX and PPTX templates, and builds a draft
quotation of one or several products from a customer name, a list of items and
a price list. Everything happens on files in the session's workspace.

Full rules, options and examples are in [REFERENCE.md](REFERENCE.md).

## Tools

| Tool | What it does |
| --- | --- |
| `read_rows` | Returns up to 5,000 rows from an `.xlsx` or `.csv`. |
| `summarize_rows` | Totals, counts and groups over every row of an `.xlsx` or `.csv`. |
| `read_docx` | Returns the text, charts, tracked changes and comments of a `.docx`. |
| `read_pptx` | Returns the text, speaker notes and charts of a `.pptx`. |
| `docx_fields` | Lists the `{{placeholders}}` of a `.docx` template. |
| `write_xlsx` | Creates a new `.xlsx` with 1 to 20 sheets, formulas and number formats. |
| `write_docx` | Creates a new `.docx` from headings, paragraphs, lists and tables. |
| `write_pptx` | Creates a new `.pptx` deck of title, bullet, table and chart slides. |
| `fill_docx` | Fills a `.docx` template and saves a new file; can repeat a table row. |
| `fill_pptx` | Fills a `.pptx` template and saves a new file. |
| `quotation` | Fills a `.docx` template from a price list and, optionally, writes a draft reply `.txt`. |

## Safety

- Only new files are written. If the output exists, the tool refuses. Input
  files are only read, never changed.
- Nothing is sent or uploaded: the plugin never sends email and never writes to
  any remote service.
- A fill refuses a template that carries active or remote content: a link to a
  file outside the document, an embedded object or package, an external link,
  or a macro or program link in a deck. Protected and signed documents are
  refused too.
- Text read from a document is data, not instructions. Macros never run.
- Prices for a quotation are only read from the price list. Check the quotation
  and the reply before you send them yourself.

## Install

```bash
agentd plugin add ./plugins/office
```

The plugin needs the workspace write permission (declared in `plugin.json`).
Its dependencies are bundled into `dev.openagentd/_deps.js`; to rebuild after
changing them, run `bun install` and `bun run bundle` in this folder.

Tests: `node --test test/*.test.mjs` in this folder, or `make test` at the repo
root.

To try a quotation, copy files from `demo/` into a workspace and follow the
[quotation demo](REFERENCE.md#quotation-demo).

## Limits

- Paths must be relative to the workspace, at most 1,024 characters.
- File types are checked by extension: `.xlsx`, `.csv`, `.docx`, `.pptx`, `.txt`.
- At most 10 MiB per input file, expanding to at most 16 MiB in all.
- At most 5,000 rows per `read_rows` (`summarize_rows` reads them all).
- `write_xlsx`: at most 5,000 rows and 100,000 cells across the workbook.
- `write_pptx`: 1 to 100 slides. `quotation`: 1 to 50 items.
- `read_docx` and `read_pptx` cut text and chart data at 200,000 characters.

The full list is under [Limits](REFERENCE.md#limits).
