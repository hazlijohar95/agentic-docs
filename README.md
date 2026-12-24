# Agentic Docs

A workspace for finance work. You pick a job, such as budget vs actual, and it opens as a real Excel workbook with a report, an inputs form and checks around it. PDFs, scans and photos can be turned into rows, with every cell linked to the place it came from.

This is a prototype: suggestions follow fixed rules, there is no login, and workbooks are saved only in the browser you use.

```bash
pnpm install
ant auth login   # or set ANTHROPIC_API_KEY, ant CLI: https://platform.claude.com/docs/en/cli-sdks-libraries/cli/quickstart
pnpm dev         # http://127.0.0.1:5180
```

`ANTHROPIC_API_KEY` can also go in `.env`. For a production build, run `pnpm build`, then `pnpm start`. `pnpm test` runs the tests.

## Structure

The workbook is the only place figures are kept. Everything else reads it or proposes a change to it.

| Part | Where | Role |
| --- | --- | --- |
| Edit | `src/lib/workbook.ts` | A plain function that changes a workbook. It can run on a copy for a preview, on the open workbook as one undo step, or in Node. |
| Command | `src/jobs/job.ts` | An edit with a title and search words. Defining it once puts it in the suggestions and in the ⌘K box. |
| Job | `src/jobs/` | A starting workbook with its commands, inputs, checks and report. The screens are the same for every job. |

To add a job, copy `src/jobs/budget-vs-actual.ts`, change it, and list it in `src/jobs/index.ts`.

### Saving

A workbook is saved in the browser (IndexedDB) about a second after each change, together with its documents and source links. Its address, `#workbook/<id>`, opens it again after a reload. If two tabs change the same workbook, both versions are kept. Code: `src/lib/saved.ts` and `src/useSaving.ts`.

### Formulas

The engine is `engine/`, our version of [duke-sheets](https://github.com/guseggert/duke-sheets) (Rust, MIT); `engine/UPSTREAM.md` lists what we changed. The app loads the build in `src/engine/duke_sheets.wasm`, so Rust is only needed to change it: run `scripts/build-engine.sh` afterwards.

Its results are tested against answers read from Google Sheets, but it can still differ from Excel without giving an error. When a workbook is opened, the app compares its results with those saved in the file and warns about any that differ.

## Tables from documents

1. The browser reads the PDF's own text and positions with pdf.js.
2. `POST /api/extract` sends the file to Claude, which returns tables. Each cell has a value, the page, and the text exactly as printed.
3. The browser looks for that text on that page and compares it with the value. This check is ordinary code (`src/lib/locate.ts`, `compare.ts`, `review.ts`).
4. After you review the columns, the table is written to the sheet as one undo step.

| Status | Meaning |
| --- | --- |
| Matches the document | The text is printed on the page and the value agrees with it. The value could still be in the wrong row or column. |
| To check | The text wasn't found, the value differs from it, or Claude was unsure. Shown in yellow. |
| From an image | The page has no text layer, so code can't check it. The app shows the page but not the exact spot. |

## Limits

- Files up to 20 MB, one extraction at a time. Very long tables can exceed one response; the app then reports an error instead of returning part of the table.
- Saved workbooks stay in one browser on one computer, and clearing its site data deletes them. Download what you need to keep.
- Undo history doesn't survive a reload.
- The downloaded workbook has the values, without the documents, source links or yellow marks. Macros in an opened file are not kept.
- Moving or sorting cells breaks their source links, because links belong to a cell address.
- The server listens on 127.0.0.1 and has no login. Add one before putting it on a network, because every extraction spends API credit.

## Built with

The spreadsheet view is [`@extend-ai/react-xlsx`](https://github.com/extend-hq/react-xlsx) (MIT). The engine comes from [duke-sheets](https://github.com/guseggert/duke-sheets) (MIT, `engine/LICENSE`).

## Licence

MIT, see `LICENSE`. The engine keeps its original copyright notice in `engine/LICENSE`.
