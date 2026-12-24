# Agentic Docs

A workspace for finance work. You pick a job, such as budget vs actual, and it opens as a real Excel workbook with a report, an inputs form and checks around it. From the report you can write a Word memo or make PowerPoint slides whose figures stay linked to the workbook. PDFs, scans and photos can be turned into rows, with every cell linked to the place it came from.

This is a prototype: suggestions follow fixed rules, there is no login, and files are saved only in the browser you use.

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
| Job | `src/jobs/` | A starting workbook with its commands, inputs, checks, report, and what a memo and slides say about it. The screens are the same for every job. |
| Figure | `src/office/figures.ts` | A text, table or chart from the workbook, under a key. Documents and slides are made from figures and refreshed from them. |

To add a job, copy `src/jobs/budget-vs-actual.ts`, change it, and list it in `src/jobs/index.ts`.

### Documents and slides

A job turns its report into one list of figures, and describes the memo and the slides as data that names figures by key. `src/office/` makes `.docx` and `.pptx` files from that, reads the figures in a file back, and writes new ones into it. These are plain functions from bytes to bytes without a browser, so a server or a command line can run the same code.

The links are ordinary parts of the file, so they are still there after editing it in Word or PowerPoint and opening it here again:

| Figure | In Word | In PowerPoint |
| --- | --- | --- |
| Text | A bookmark named after the key | The name of the text box |
| Table | The table's title | The name of the table |
| Chart | Not supported | The name of the chart, with its data in the workbook inside |

When a file differs from its workbook, the app lists each difference and changes nothing until you choose to update. A figure in Word that someone typed over is reported and never overwritten. The Word editor drops the links of a paragraph when its formatting changes, so `src/office/keep-links.ts` puts them back whenever the file leaves the editor.

New files start from `public/blank.docx` and `public/blank.pptx`. Edit those in Word or PowerPoint to change the styles, fonts and colours. Slides can be typed on, moved around, added and deleted here; there are no tools for pictures, colours or animations yet. The Word editor is the one from `react-docx`.

### Saving

A file is saved in the browser (IndexedDB) about a second after each change, a workbook together with its source documents and source links. Its address, such as `#workbook/<id>` or `#slides/<id>`, opens it again after a reload. If two tabs change the same file, both versions are kept. Code: `src/lib/saved.ts` and `src/useSaving.ts`.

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
- Saved files stay in one browser on one computer, and clearing its site data deletes them. Download what you need to keep.
- Undo history doesn't survive a reload. For documents and slides it also ends when you go to another page.
- A Word or PowerPoint file opened from disk doesn't know its workbook, so you choose which one to compare it with.
- The downloaded workbook has the values, without the documents, source links or yellow marks. Macros in an opened file are not kept.
- Moving or sorting cells breaks their source links, because links belong to a cell address.
- The server listens on 127.0.0.1 and has no login. Add one before putting it on a network, because every extraction spends API credit.

## Built with

The editors and viewers are [`react-xlsx`](https://github.com/extend-hq/react-xlsx), [`react-docx`](https://github.com/extend-hq/react-docx) and [`react-pptx`](https://github.com/extend-hq/react-pptx) by Extend (MIT). Editing slides (`src/outputs/ObjectEditor.tsx`, `src/outputs/inline-text.ts` and `src/office/objects.ts`) is adapted from the playground of `react-pptx`, which isn't part of its package. `patches/` holds a small fix to `react-docx`: changing a paragraph's style also changes its formatting and list numbering. Check whether it is still needed when you update the package. The engine comes from [duke-sheets](https://github.com/guseggert/duke-sheets) (MIT, `engine/LICENSE`).

## Licence

MIT, see `LICENSE`. The engine keeps its original copyright notice in `engine/LICENSE`.
