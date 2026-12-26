# Agentic Docs

A workspace for finance work. You pick a job, budget vs actual or this year vs last year, and it opens as a real Excel workbook with a report, an inputs form and checks around it. From the report, or from cells you name in any other workbook, you can write a Word memo or make PowerPoint slides whose figures stay linked to the workbook. PDFs, scans and photos can be turned into rows, with every cell linked to the place it came from.

An assistant beside the sheet answers questions about it and proposes changes, which you see cell by cell before you apply them. It runs on the AI you choose: your own key for Claude, OpenAI, Gemini, OpenRouter and others, or a model on your own computer. Everything else works without AI.

This is a prototype. Try it at https://app.flightworkly.com, or run it yourself. Files are saved in the browser you use, and in your account too if the server has accounts and you sign in.

```bash
pnpm install
pnpm dev         # http://127.0.0.1:5180
```

No AI is needed to start. To use the assistant or read tables from documents, choose "Change model" in the Assistant panel and enter your own key, or set up one model for everyone as *Assistant* below explains. For a production build, run `pnpm build`, then `pnpm start`. `pnpm test` runs the tests. GitHub runs the build, the tests and the Docker setup for every pull request.

## Host it yourself

You need Docker with Compose. The first line makes the access key, once; the second starts the server:

```bash
echo "AGENTIC_DOCS_API_KEY=$(openssl rand -hex 32)" >> .env
docker compose up -d
```

The app and the API are now on http://127.0.0.1:5180. The browser asks for a password, which is the access key; the user name can be anything. People can use the assistant with their own AI key. To give everyone a model, add it to `.env` as *Assistant* below explains.

Without Docker, use Node 24 or later and pnpm: `pnpm install && pnpm build && pnpm start`. It reads the same `.env`.

**Other computers.** The server speaks plain HTTP, so put a reverse proxy with HTTPS, such as Caddy or nginx, in front of it on the same machine. Without one, the key and the files can be read on the way. To listen elsewhere, set `LISTEN=0.0.0.0:5180` for Docker, or `HOST` and `PORT` for `pnpm start`.

**Access.** Without accounts there is one key for everyone. Without a key the API is off, and without either the server refuses to listen on anything but this computer. `GET /health` is the only address that needs no key.

### Accounts

With accounts, anyone can open the app and work in their browser without signing in. Whoever signs in gets their files on every computer, and can use the server's AI. The access key is then only for the API. You need a Postgres database, and a mail server for the codes that people sign in with. Compose can run the database:

```bash
PASSWORD=$(openssl rand -hex 24)
cat >> .env <<END
COMPOSE_PROFILES=accounts
POSTGRES_PASSWORD=$PASSWORD
DATABASE_URL=postgres://postgres:$PASSWORD@database:5432/postgres
AUTH_SECRET=$(openssl rand -hex 32)
APP_URL=https://docs.example.com
SMTP_URL=smtps://user:password@mail.example.com
MAIL_FROM=docs@example.com
TRUST_PROXY=1
END
docker compose up -d
```

| Setting | |
| --- | --- |
| `DATABASE_URL` | Any Postgres. The server makes its tables itself. Back this database up: it has the accounts and their files. After you put a backup back, browsers send what it lacks. Where both have a version of a file, both are kept |
| `APP_URL` | Where people open the app. Use HTTPS, or sessions can be read on the way |
| `AUTH_SECRET` | At least 32 characters. Changing it signs everyone out |
| `SMTP_URL`, `MAIL_FROM` | Any mail server. If `APP_URL` is on `localhost` you can leave them out, and the codes are written to the server log |
| `ALLOWED_EMAILS` | Who can have an account, such as `@example.com, someone@else.com`. Everyone if you leave it out |
| `AI_DAILY_LIMIT` | Requests to the server's AI for each account and day, 200 if you leave it out. One question can take several |
| `TRUST_PROXY=1` | Set it when a reverse proxy adds `X-Forwarded-For`, or all visitors together share the limits on codes for signing in. Leave it out without a proxy, because visitors could then make addresses up |

Files are stored as they are, not encrypted, so whoever runs the server or its database can read them. An account holds up to 1 GB, and one file with its documents up to 64 MB.

### On Cloudflare

The app can also run on Cloudflare Workers with accounts, as https://app.flightworkly.com does. People bring their own AI key or a model on their computer there, a file with its documents can be up to 20 MB, and there is no `/v1`. You need the Workers Paid plan to email everyone, a domain with Email Sending turned on, and any Postgres that Cloudflare can reach.

Set your own account, domain, sender and region in `cloudflare.config.ts`. Put the secrets in `.env.deploy`, which git ignores:

```bash
DATABASE_URL=postgres://...    # with sslmode=verify-full
AUTH_SECRET=...                # openssl rand -hex 32
ALLOWED_EMAILS=you@example.com # who can have an account. Empty for everyone
```

```bash
pnpm run deploy   # makes or updates the tables, then builds and publishes
```

To try it on your own computer, put the same three in `.env.cloudflare` with another database, run `node --env-file=.env.cloudflare server/prepare-database.ts` and then `pnpm exec cf dev --mode cloudflare`. Emails are then only written to the log.

## API

Three calls make a memo or slides from a workbook and keep them up to date, and one changes a workbook. They need no AI key, and the server neither stores nor logs what is in the files.

The workbook needs figures. Either name cells in any Excel workbook, as *Figures from any workbook* below explains, or start a job in the app, run "Compare actuals with budget" and download it.

```bash
export KEY=...   # AGENTIC_DOCS_API_KEY from .env
export API=http://127.0.0.1:5180/v1

# Create a memo. Use format=pptx for slides.
curl -sS --fail-with-body "$API/create" -H "Authorization: Bearer $KEY" \
  -F "workbook=@Budget vs actual.xlsx" -F format=docx -o created.json &&
  jq -r .file.data created.json | base64 -d > memo.docx
jq '{code, message, warnings}' created.json

# Compare it with a newer version of the workbook.
curl -sS "$API/compare" -H "Authorization: Bearer $KEY" \
  -F "workbook=@Budget vs actual.xlsx" -F file=@memo.docx | jq

# Update it.
curl -sS --fail-with-body "$API/update" -H "Authorization: Bearer $KEY" \
  -F "workbook=@Budget vs actual.xlsx" -F file=@memo.docx -o updated.json &&
  jq -r .file.data updated.json | base64 -d > memo-updated.docx
jq '{code, message, updated, kept, warnings}' updated.json

# Change a workbook.
curl -sS --fail-with-body "$API/change" -H "Authorization: Bearer $KEY" \
  -F "workbook=@Budget vs actual.xlsx" \
  -F 'operations=[{"do":"write","at":"Actuals!D2","rows":[[415000]]},{"do":"run_command","command":"compare"}]' -o changed.json &&
  jq -r .file.data changed.json | base64 -d > "Budget vs actual (new).xlsx"
jq '{code, message, changed, warnings}' changed.json
```

| Call | Fields | Answer |
| --- | --- | --- |
| `POST /v1/create` | `workbook`, `format` (`docx` or `pptx`) | `file`, `linked`, `warnings` |
| `POST /v1/compare` | `workbook`, `file` | `linked`, `differences`, `warnings` |
| `POST /v1/update` | `workbook`, `file` | `file`, `linked`, `updated`, `kept`, `warnings` |
| `POST /v1/change` | `workbook`, `operations` (a JSON list, see *Operations* below) | `file`, `changed`, `figures`, `warnings`, and the report if it is a job's workbook |

`file` has a `name`, a `type` and the content as base64 in `data`. The answer is JSON so that the figures that were left alone, and any warning, always arrive with the file. `linked` is the number of linked figures in it. In `changed`, a cell with `removed` went with its row or column, and is named by its old place. Each difference has a `key`, a `label`, the `old` and `new` value (text, or rows for a table or chart) and a `status`:

| Status | Meaning | On update |
| --- | --- | --- |
| `outdated` | The file shows another value than the workbook. | Written |
| `edited` | Someone typed over a figure in Word or deleted it, used tracked changes on it, or changed the columns of a table. `old` is null when the file no longer shows one clear value. | Left alone |
| `missing` | The workbook no longer has this figure. `new` is null. | Left alone |

Word deletes the link of a figure when someone types over all of it, so a figure that was typed over and one that was deleted look the same. Typing inside a table cell, into the middle of a figure in Word, or in a linked text box on a slide can't be told apart from an old value. It counts as `outdated` and is replaced; `updated` then holds what was there in `old`.

**Read the warnings.** They say when a number may be wrong:

| Code | Meaning |
| --- | --- |
| `differs_from_saved` | A formula gives another result here than the one saved in the file, usually by Excel. |
| `not_compared` | The file has formulas without a saved result, so nothing could be compared. |
| `can_differ_from_excel` | A formula uses a function that is known to give another result than Excel without an error. |
| `check_failed` | A check of the job failed, for example an account without a budget. |
| `figure_left_out` | Named cells can't be used, for example because they hold an error or are empty. |

A workbook downloaded from this app holds this engine's own results, so `differs_from_saved` can't find a difference from Excel in it.

An error has a `code` and a `message`, and never a file:

| Status | Codes |
| --- | --- |
| 400, 401, 404 | `invalid_request`, `unauthorized`, `not_found` |
| 413, 415 | `too_large`, `wrong_file_type` |
| 422 | `unknown_job` (no job and no named figures), `no_report`, `unreliable_report` (an amount in the report is an error, text or empty, two totals share a name, or no named figure can be used), `no_linked_figures`, `unreadable_file`, `too_complex` |
| 500, 503 | `internal`, `busy` (try again), `access_not_configured` |

Limits: 20 MB for each file, 100 MB and 5,000 parts once unpacked, 30 seconds for each request, two at a time and eight waiting. `/v1` stays compatible: new fields can appear, and anything that would break a program gets a new version.

The calls are functions without HTTP, `runOffice` in `server/office.ts` and `runWorkbook` in `server/workbook.ts`. `server/runner.ts` runs them in a thread of its own for each request, so that a hostile file can't stop the server.

## Use it from Claude and other agents

An MCP server lets an agent on your own computer go from an accounting export to a finished memo. It needs Node 24 or later, but no Docker, access key or AI key.

Run `pnpm install` here once. Then add it to Claude Code with the folder it may use:

```bash
claude mcp add agentic-docs -- node "$PWD/server/mcp.ts" ~/Documents/Finance
```

For Claude Desktop and other apps, put this in their MCP settings, with full paths:

```json
{
  "mcpServers": {
    "agentic-docs": {
      "command": "node",
      "args": ["/path/to/agentic-docs/server/mcp.ts", "/path/to/Finance"]
    }
  }
}
```

Then ask, for example: "Compare actuals.csv with budget.xlsx in a new workbook and write a memo about it", "There is no budget, so compare with last year instead", or "Update the board memo from Budget vs actual.xlsx."

| Tool | What it does |
| --- | --- |
| `list_files` | Lists the spreadsheets, memos and slides in your folders, newest first |
| `read_spreadsheet` | Shows the cells of any Excel or CSV file as they were saved |
| `start_comparison` | Makes a new workbook without accounts, to compare actuals with a budget or with last year |
| `import_accounts` | Fills Actuals, Budget or Last year from a file. The agent names the columns and rows, and which accounts, such as interest and tax, come below operating profit |
| `write_accounts` | Fills one of them with amounts that aren't in a spreadsheet |
| `compare_accounts` | Builds the Variance sheet and answers with the report |
| `read_report` | Reads the totals, marked variances, failed checks and warnings |
| `change_workbook` | Changes any Excel workbook: cells, formulas, formats, rows, columns, sheets and named figures. See *Operations* below |
| `create_document` | Makes a memo or slides |
| `compare_document`, `update_document` | The same as in the API, on the file itself |

The agent passes file names and a layout, not the numbers: an import copies them, and the workbook's formulas calculate the results. An amount that isn't clear, such as `1.250` as text or `500 Cr`, stops the import and nothing is written. The answer to an import has the totals that were written and the rows that were skipped, to compare with the source.

- It reads and writes only in the folders you name, up to 20 MB for each file. You can name several.
- Creating never overwrites a file. The other tools change a file in place, so an agent's app should ask you first. They refuse if it is read-only or open in Word, Excel or PowerPoint.
- A workbook with content that saving here would lose, such as macros, is left alone. *Limits* below lists what that is. Rows, columns and names can still be changed, because that is done in the file itself.
- What the agent reads goes to its AI provider: the cells of a spreadsheet, the report, and the figures that differ.

Code: `server/mcp.ts` has the tools, `server/workbook.ts` and `server/office.ts` do the work without MCP or HTTP, and `server/files.ts` handles the files.

## Structure

The workbook is the only place figures are kept. Everything else reads it or proposes a change to it.

| Part | Where | Role |
| --- | --- | --- |
| Operation | `src/jobs/operations.ts` | One change to a workbook as plain data. Buttons, ⌘K, the assistant, agents and the API all send these. |
| Command | `src/jobs/job.ts` | A change that belongs to a job, with a title and search words. Defining it once puts it in the suggestions, in the ⌘K box and within reach of the assistant. |
| Job | `src/jobs/` | A starting workbook with its commands, inputs, checks, report, and what a memo and slides say about it. The screens are the same for every job. |
| Figure | `src/office/figures.ts` | A text, table or chart from the workbook, under a key. Documents and slides are made from figures and refreshed from them. |

To compare actuals with something else, copy `src/jobs/year-on-year.ts`. Another kind of job is a `Job` from `src/jobs/job.ts`, as `src/jobs/comparison.ts` makes one. List it in `src/jobs/index.ts`.

### Operations

`runOperations` takes the bytes of a workbook and a list of operations, and returns new bytes. It does all of them or none, in order. `previewOperations` says what they would do: each step in words, and every cell that will show something else. Cells that only moved don't count.

| `do` | Fields |
| --- | --- |
| `write` | `at`: the top left cell, `Sales!B4`. `rows`: a block of numbers, text, formulas that start with `=`, or `null` to empty a cell. An apostrophe in front keeps text as it is |
| `format` | `cells`, with `number_format`, `bold` or both |
| `insert`, `delete` | `lines`: `Sales!5:7` or `Sales!C:D`. `like` says which neighbour new ones look like, `before` or `after` |
| `name_figure` | `name` and `cells`, or `null` to remove the name |
| `add_sheet` | `name` |
| `run_command` | `command`: the id of a command of the workbook's job, such as `compare` |

A formula that can't be calculated is refused, because Excel would call the file damaged. So is writing into a merged, protected or spilled cell. A program is held to more than a person, who sees what they overwrite: it can't replace a formula with a value, or put something in a job's sheet that the job can't read.

### Assistant

Ask in the Assistant panel or in the ⌘K box. The model gets an outline of the workbook, reads the cells it needs, and proposes operations. Nothing is written until you choose Apply, and each change is one undo step. Changing the workbook while a proposal is open withdraws it.

"Change model" in the panel decides who answers. Reading tables from documents uses the same choice.

| Choice | Where the request goes |
| --- | --- |
| This app's server | To the server, which asks the model it was set up with. It adds the instructions and tools itself, so it can't be used for other things |
| Your own key or model | From your browser straight to the service: Anthropic, OpenAI, Google Gemini, OpenRouter, Mistral, Groq, DeepSeek, xAI, Together, or any other address that speaks OpenAI's Chat Completions |
| A model on your computer | From your browser to Ollama or LM Studio, so nothing leaves the computer |

Your own key never reaches this app's server. It is kept unencrypted in your browser until you choose the server again, or "Forget this key" where the app has no server. If the app isn't on `localhost`, a program on your computer has to allow its address (CORS, `OLLAMA_ORIGINS` for Ollama), and Chrome asks once whether the site may reach your computer. To use a Claude subscription instead of a key, add the MCP server above to Claude Code.

The model has to support tools. To read a PDF or photo it has to accept files, and not every service does.

To set up the server's own model, put this in `.env` and restart:

```bash
AI_BASE_URL=https://openrouter.ai/api/v1   # any address that speaks OpenAI's Chat Completions
AI_MODEL=...                               # the name the service gives the model
AI_API_KEY=...                             # leave it out if the service needs none
```

From Docker, a model on the same machine is at `http://host.docker.internal:11434/v1`. Without these settings the server uses Claude:

```bash
ant auth login   # or set ANTHROPIC_API_KEY, ant CLI: https://platform.claude.com/docs/en/cli-sdks-libraries/cli/quickstart
```

With Claude, Opus 5.6 is the default. It needs an Anthropic organization that keeps data for 30 days, and if it declines a request, Anthropic answers with another Claude model.

Code: `src/ai/model.ts` is what the app needs from a model, and `claude.ts` and `openai.ts` provide it. `assistant.ts` has the instructions, the tools and the loop, and `outline.ts` describes a workbook in words.

### Figures from any workbook

When you open a workbook in which nothing is named, the Figures panel lists the results and small tables that stand out, with a few ticked. Choose "Write a memo" or "Make slides" and they are named and linked in one step. This is done with rules in the browser, without AI: totals, sums and formulas come first, and `src/lib/find-figures.ts` has the details. The company, period and currency it finds go under the title once you have checked them. The company and currency are remembered in your browser for the next file.

To choose for yourself, select cells, open Figures and give them a name. One cell becomes text with its number format, and several become a table whose first row is the heading. "Write a memo" and "Make slides" then use every named figure, after those of the report if the workbook has one.

The name is an ordinary Excel name that starts with `fig_`, such as `fig_Gross_margin`. You can also add one in Excel's Name Manager, where it follows its cells when rows are added. Names keep only letters, digits and underscores, so "Gross margin %" reads "Gross margin".

- A figure is one block of up to 500 rows and 20 columns on one sheet. A slide has room for 11 rows; a longer table is only in the memo.
- Cells with an error and empty cells are left out, with the reason, instead of being written.
- Cells on a job's Variance sheet can't be named, because comparing again can put another account there.

Code: `src/lib/named-figures.ts` reads them, `src/office/names.ts` writes a name into the file without touching the rest, and `src/jobs/named-publication.ts` lays out the memo and slides.

### Rows and columns

Right-click a cell or a heading to insert or delete rows and columns, or search for it with ⌘K. Select several to insert or delete that many. New ones get the format of the row or column you started from, and each change is one undo step.

Everything that points at cells follows them: formulas on every sheet, names and so linked figures, tables, merged cells, filters, conditional formats, drop-down lists, comments, pictures and charts. A formula whose cells are deleted says `#REF!`, as in Excel. The change is made in the file itself, so macros and other content the engine doesn't know stay in it.

It refuses, with the reason, where Excel would too: a part of a pivot table or of an array formula, the headings of a table, a protected sheet. It also refuses to delete a table column that a formula names. In a job's workbook the first rows and columns stay, because the job finds its content there by place.

Code: `src/lib/structure.ts` has the rules for what moves where, `src/lib/formula.ts` changes the references in a formula, and `src/office/structure.ts` applies both to a file and writes the new results.

### Workbook and document side by side

In a window at least 1080 pixels wide, a document or slides open beside the workbook they take their figures from. Click in the document, select cells in the sheet and choose "Insert in document": the cells get a name if they have none, and the figure lands at the caret or replaces the selected words. A table goes below the paragraph. On slides a figure takes free space on the slide you are on, or a new slide after it. When a number changes in the sheet, the file beside it says so at once, and still changes only when you choose to update.

A file follows one workbook. A blank or opened file gets its workbook with the first figure you insert. The Figures panel lists the files made from a workbook.

Code: `src/App.tsx` decides what stands side by side, `src/office/insert.ts` puts a figure in a document, and `insertFigure` in `src/office/slides.ts` puts one on a slide.

### Documents and slides

A job turns its report into one list of figures, and describes the memo and the slides as data that names figures by key. `src/office/` makes `.docx` and `.pptx` files from that, reads the figures in a file back, and writes new ones into it. These are plain functions from bytes to bytes without a browser, so a server or a command line can run the same code.

The links are ordinary parts of the file, so they are still there after editing it in Word or PowerPoint and opening it here again:

| Figure | In Word | In PowerPoint |
| --- | --- | --- |
| Text | A bookmark named after the key | The name of the text box |
| Table | The table's title | The name of the table |
| Chart | Not supported | The name of the chart, with its data in the workbook inside |

Word deletes a bookmark when someone types over all of its text. A memo therefore also lists the keys it should have, in the document variable `linkedFigures`, so that such a figure is still reported.

When a file differs from its workbook, the app lists each difference and changes nothing until you choose to update. A figure in Word that someone typed over is reported and never overwritten, and so is a table whose columns were changed. The Word editor drops the links of a paragraph when its formatting changes, so `src/office/keep-links.ts` puts them back whenever the file leaves the editor.

New files start from `public/blank.docx` and `public/blank.pptx`. Edit those in Word or PowerPoint to change the styles, fonts and colours. Slides can be typed on, moved around, added and deleted here; there are no tools for pictures, colours or animations yet. The Word editor is the one from `react-docx`.

### Saving

A file is saved in the browser (IndexedDB) about a second after each change, a workbook together with its source documents and source links. Its address, such as `#workbook/<id>` or `#slides/<id>`, opens it again after a reload. If two tabs change the same file, both versions are kept. Code: `src/lib/saved.ts` and `src/useSaving.ts`.

For someone who is signed in, the browser is still where the work happens, so it goes on without a connection. A few seconds after a save, and whenever the app comes back to the front, `src/lib/sync.ts` compares the browser with the account:

- When two devices changed the same file, the first one to sync keeps its place and the other stays beside it as "(other version)".
- An open file is never replaced. The app says that there is a newer version, and you choose when to open it.
- An edit wins from a deletion on another device.
- Signing out takes the account's files out of the browser, and closes them in other tabs. A file that couldn't be sent stays, and is never sent to another person's account.
- A file that can't be read or sent is named on the home page, and the others still sync.

The server stores each file as one package it doesn't look into, with a version number. Code: `src/lib/parcel.ts` makes the package, and `server/accounts.ts` and `server/account-routes.ts` keep it. Signing in uses [Better Auth](https://github.com/better-auth/better-auth) (MIT), called from four routes of the app instead of exposing its own.

### Formulas

The engine is `engine/`, our version of [duke-sheets](https://github.com/guseggert/duke-sheets) (Rust, MIT); `engine/UPSTREAM.md` lists what we changed. The app loads the build in `src/engine/duke_sheets.wasm`, so Rust is only needed to change it: run `scripts/build-engine.sh` afterwards.

Its results are tested against answers read from Google Sheets, but it can still differ from Excel without giving an error. When a workbook is opened, the app compares its results with those saved in the file and warns about any that differ.

## Tables from documents

1. The browser reads the PDF's own text and positions with pdf.js.
2. The model you chose gets the file and returns tables. Each cell has a value, the page, and the text exactly as printed.
3. The browser looks for that text on that page and compares it with the value. This check is ordinary code (`src/lib/locate.ts`, `compare.ts`, `review.ts`).
4. After you review the columns, the table is written to the sheet as one undo step.

| Status | Meaning |
| --- | --- |
| Matches the document | The text is printed on the page and the value agrees with it. The value could still be in the wrong row or column. |
| To check | The text wasn't found, the value differs from it, or the model was unsure. Shown in yellow. |
| From an image | The page has no text layer, so code can't check it. The app shows the page but not the exact spot. |

## Marketing page

`site/` is the public page with the waitlist, a Cloudflare Worker with static files and a D1 database. It has its own packages, so run `pnpm install` here first and then in `site/`:

```bash
cd site && pnpm install
pnpm dev          # http://127.0.0.1:5190
pnpm run deploy   # builds it, and creates the database the first time
```

The demo at the top writes its memo and slides with the code of the app (`src/jobs/comparison-publication.ts`). Its totals are worked out in `site/src/demo/model.ts`, and `tests/site.test.ts` checks them against the spreadsheet engine. The app and the page share their fonts and colours in `src/theme.css`. Set `SITE_URL` in `site/vite.config.ts` to the public address, so that link previews have a picture.

To read the waitlist, find the id with `pnpm exec cf d1 list` and run `pnpm exec cf d1 query <id> --sql "SELECT * FROM waitlist ORDER BY joined_at"`. The page tells people to open an issue on GitHub to be removed. Do that with `--sql "DELETE FROM waitlist WHERE email = '...'"`, with the address in lower case.

## Limits

- Files up to 20 MB, one extraction at a time. Very long tables can exceed one response; the app then reports an error instead of returning part of the table.
- Without an account, saved files stay in one browser on one computer, and clearing its site data deletes them. Download what you need to keep.
- Accounts are for one person each. Files can't be shared, and two people can't work in one file. The model you chose and the assistant's conversation don't go along to other devices.
- The spreadsheet engine doesn't keep everything Excel can put in a workbook: macros, data connections, embedded objects, comment threads, and some pictures and drawings are lost. The app says so when you open such a file and works on a copy, but it can't tell for an old `.xls` file.
- The assistant can't open or edit a memo or slides, and a conversation ends with a reload. How well another model reads documents or uses the tools depends on the model.
- Undo history doesn't survive a reload. For documents and slides it also ends when you go to another page.
- A Word or PowerPoint file opened from disk doesn't know its workbook, so you choose which one to compare it with.
- The downloaded workbook has the values, without the documents, source links or yellow marks.
- Moving or sorting cells breaks their source links, because links belong to a cell address. They do follow when rows or columns are added or deleted.
- A new row in a table doesn't get the formulas of its calculated columns, and references through several sheets, such as `Jan:Mar!B5`, stay as they are when rows are added to one of them.
- The API has one access key, also with accounts: everyone who has it can use all of it. Without accounts, everyone with the key can also spend the server's AI credit.

## Built with

The editors and viewers are [`react-xlsx`](https://github.com/extend-hq/react-xlsx), [`react-docx`](https://github.com/extend-hq/react-docx) and [`react-pptx`](https://github.com/extend-hq/react-pptx) by Extend (MIT). Editing slides (`src/outputs/ObjectEditor.tsx`, `src/outputs/inline-text.ts` and `src/office/objects.ts`) is adapted from the playground of `react-pptx`, which isn't part of its package. `patches/` holds a small fix to `react-docx`: changing a paragraph's style also changes its formatting and list numbering. Check whether it is still needed when you update the package. The engine comes from [duke-sheets](https://github.com/guseggert/duke-sheets) (MIT, `engine/LICENSE`).

## Licence

MIT, see `LICENSE`. The engine keeps its original copyright notice in `engine/LICENSE`.
