import { mkdtempSync, readFileSync, realpathSync, rmSync, statSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { Client } from "@modelcontextprotocol/client";
import { StdioClientTransport } from "@modelcontextprotocol/client/stdio";
import { initWasm } from "@extend-ai/react-xlsx/vanilla";
import { strFromU8, strToU8 } from "fflate";
import { afterAll, beforeAll, beforeEach, expect, test, vi } from "vitest";
import { applyEdit, type Engine, write } from "../src/lib/workbook.ts";
import { readFigures } from "../src/office/document.ts";
import { pack, unpack } from "../src/office/package.ts";

// Every call starts a thread with its own engine, which takes far longer on a busy build machine.
vi.setConfig({ testTimeout: 30_000, hookTimeout: 30_000 });

/** An export as accounting software makes it: text amounts, negative costs, subtotals, and a total column. */
const ACTUALS = `Profit and loss,,,,,
Example Trading,,,,,
,,,,,
Code,Account,Jan 2026,Feb 2026,Note,Total
,Income,,,,
0400,"Sales, net","100,000.00","120,000.50",,"220,000.50"
0410,Services,"20,000.00",-,,"20,000.00"
,Total income,"120,000.00","120,000.50",,"240,000.50"
,Expenses,,,,
6000,Salaries,"(60,000.00)","(61,000.00)",,"(121,000.00)"
6100,Marketing,"(10,000.00)","(34,000.00)",,"(44,000.00)"
6200,Refunds received,500.00,,,500.00
,Total expenses,"(69,500.00)","(95,000.00)",,"(164,500.00)"
`;
const PERIODS = [{ name: "Jan 2026", column: "C" }, { name: "Feb 2026", column: "D" }];
const FROM_CSV = {
  code_column: "A",
  account_column: "B",
  periods: PERIODS,
  blocks: [{ type: "Revenue", first_row: 5, last_row: 8 }, { type: "Cost", first_row: 9, last_row: 13, reverse_sign: true }],
};
const BUDGET = [
  { code: "0400", account: "Sales, net", type: "Revenue", amounts: [110_000, 110_000] },
  { code: "0410", account: "Services", type: "Revenue", amounts: [20_000, null] },
  { code: "6000", account: "Salaries", type: "Cost", amounts: [60_000, 60_000] },
  { code: "6100", account: "Marketing", type: "Cost", amounts: [10_000, 10_000] },
  { code: "6200", account: "Refunds received", type: "Cost", amounts: [0, 0] },
];

let engine: Engine;
let folder: string;
let client: Client;
const book = "book.xlsx";
const at = (name: string) => join(folder, name);

async function call(name: string, args: Record<string, unknown>) {
  const { content, isError = false } = await client.callTool({ name, arguments: args });
  const [first] = content;
  if (first?.type !== "text") throw new Error("The answer has no text.");
  return { isError, text: first.text, answer: isError ? null : JSON.parse(first.text) };
}
const refusal = async (name: string, args: Record<string, unknown>) => {
  const before = readFileSync(at(book));
  const { isError, text } = await call(name, args);
  expect(isError).toBe(true);
  expect(readFileSync(at(book)).equals(before)).toBe(true);
  return text;
};

beforeAll(async () => {
  engine = await initWasm(readFileSync(new URL("../src/engine/duke_sheets.wasm", import.meta.url)));
  folder = realpathSync(mkdtempSync(join(tmpdir(), "agentic-docs-")));
  client = new Client({ name: "test", version: "1.0.0" });
  await client.connect(new StdioClientTransport({ command: process.execPath, args: [fileURLToPath(new URL("../server/mcp.ts", import.meta.url)), folder] }));
});
afterAll(async () => {
  await client?.close();
  rmSync(folder, { recursive: true, force: true });
});
beforeEach(async () => {
  rmSync(at(book), { force: true });
  writeFileSync(at("actuals.csv"), ACTUALS);
  await call("start_comparison", { against: "budget", save_as: book, company: "Example Trading", period: "January and February 2026", currency: "MYR" });
});

const set = (at: string, value: string | number) => ({ do: "write", at, rows: [[value]] });
const name = (label: string, cells: string | null) => ({ do: "name_figure", name: label, cells });

test("goes from an export to a memo without opening the app", async () => {
  const seen = await call("read_spreadsheet", { file: "actuals.csv" });
  expect(seen.answer).toMatchObject({ sheets: [{ name: "CSV", rows: 13, columns: 6 }], nextRow: null });
  expect(seen.answer.rows).toContainEqual({ row: 6, A: "0400", B: "Sales, net", C: "100,000.00", D: "120,000.50", F: "220,000.50" });

  const imported = await call("import_accounts", { workbook: book, sheet: "Actuals", source: "actuals.csv", ...FROM_CSV });
  expect(imported.answer).toMatchObject({
    saved: at(book),
    accountsWritten: 5,
    totalsWritten: { Revenue: { "Jan 2026": 120_000, "Feb 2026": 120_000.5 }, Cost: { "Jan 2026": 69_500, "Feb 2026": 95_000 } },
    skipped: [{ row: 5, label: "Income", reason: "no amounts" }, { row: 8, label: "Total income", reason: "a total" }, { row: 9, label: "Expenses", reason: "no amounts" }, { row: 13, label: "Total expenses", reason: "a total" }],
    report: null,
  });
  expect(await refusal("compare_accounts", { workbook: book })).toContain("The Budget sheet has no accounts yet.");

  await call("write_accounts", { workbook: book, sheet: "Budget", periods: PERIODS.map(({ name }) => name), accounts: BUDGET });
  const compared = (await call("compare_accounts", { workbook: book })).answer;
  expect(compared.inputs.Company).toEqual({ cell: "Inputs!B3", value: "Example Trading" });
  expect(compared.report.totals).toEqual([
    { label: "Total revenue", actual: 240_000.5, budget: 240_000, variance: 0.5 },
    { label: "Total costs", actual: 164_500, budget: 140_000, variance: -24_500 },
    { label: "Operating profit", actual: 75_500.5, budget: 100_000, variance: -24_499.5 },
  ]);
  expect(compared.report.marked).toEqual([{ label: "Marketing", actual: 44_000, budget: 20_000, variance: -24_000, comment: "", commentCell: "Variance!I5" }]);
  expect(compared.failedChecks.map(({ title }: { title: string }) => title)).toEqual(["Every marked variance is explained"]);
  expect(compared.warnings).toEqual([]);

  const commented = (await call("change_workbook", { workbook: book, operations: [set("Variance!I5", "A trade fair moved to February.")] })).answer;
  expect(commented).toMatchObject({ changed: [{ cell: "Variance!I5", before: null, after: "A trade fair moved to February." }], failedChecks: [] });

  const created = await call("create_document", { workbook: book, save_as: "memo.docx" });
  expect(created.answer.warnings).toEqual([]);
  const figures = new Map(readFigures(new Uint8Array(readFileSync(at("memo.docx")))));
  expect(figures.get("fig_operating_profit_actual")).toBe("75,501");
  expect(JSON.stringify(figures.get("fig_marked"))).toContain("A trade fair moved to February.");
  rmSync(at("memo.docx"));

  const { mtimeMs } = statSync(at(book));
  expect((await call("read_report", { workbook: book })).answer.report).toEqual(commented.report);
  expect(statSync(at(book)).mtimeMs).toBe(mtimeMs);
});

test("importing again after comparing covers the new accounts and keeps comments", async () => {
  const names = PERIODS.map(({ name }) => name);
  for (const sheet of ["Actuals", "Budget"]) await call("write_accounts", { workbook: book, sheet, periods: names, accounts: BUDGET.map((line) => ({ ...line, amounts: sheet === "Actuals" ? [50_000, 90_000] : line.amounts })) });
  await call("compare_accounts", { workbook: book });
  await call("change_workbook", { workbook: book, operations: [set("Variance!I5", "Known.")] });
  const { answer } = await call("import_accounts", { workbook: book, sheet: "Actuals", source: "actuals.csv", ...FROM_CSV });
  expect(answer.report.totals[2]).toMatchObject({ actual: 75_500.5 });
  expect(answer.report.marked).toMatchObject([{ label: "Marketing", comment: "Known." }]);

  const quarter = await call("write_accounts", { workbook: book, sheet: "Budget", periods: [...names, "Mar 2026"], accounts: BUDGET.map((line) => ({ ...line, amounts: [...line.amounts, 1] })) });
  expect(quarter.answer.failedChecks[0]).toMatchObject({ title: "Both sheets have the same periods", detail: "Actuals has Jan 2026, Feb 2026. Budget has Jan 2026, Feb 2026, Mar 2026." });
});

test("reads an Excel export by its saved values, dates and codes", async () => {
  const source = applyEdit(engine, new Uint8Array(readFileSync(new URL("../public/blank.xlsx", import.meta.url))), (workbook) => {
    const sheet = workbook.getSheet(0);
    write(sheet, 0, 2, 46_023, { numberFormat: { formatString: "mmm yyyy" } });
    write(sheet, 1, 0, 4000);
    write(sheet, 1, 1, "Sales");
    write(sheet, 1, 2, "=40000+2000");
    workbook.addSheet("Empty");
  });
  writeFileSync(at("export.xlsx"), source);
  const seen = (await call("read_spreadsheet", { file: "export.xlsx" })).answer;
  expect(seen.rows).toEqual([{ row: 1, C: "Jan 2026" }, { row: 2, A: 4000, B: "Sales", C: 42_000 }]);
  const from = { workbook: book, sheet: "Actuals", source: "export.xlsx", code_column: "A", account_column: "B", periods: [{ name: "Jan 2026", column: "C" }], blocks: [{ type: "Revenue", first_row: 2, last_row: 2 }] };
  expect(await refusal("import_accounts", from)).toContain(`Name one of the sheets: ${seen.sheet}, Empty.`);
  expect((await call("import_accounts", { ...from, source_sheet: seen.sheet })).answer.totalsWritten.Revenue).toEqual({ "Jan 2026": 42_000 });

  const unsaved = unpack(source);
  for (const [name, part] of Object.entries(unsaved)) if (name.startsWith("xl/worksheets/sheet")) unsaved[name] = strToU8(new TextDecoder().decode(part).replace(/<v>42000<\/v>/, ""));
  writeFileSync(at("export.xlsx"), pack(unsaved));
  expect((await call("read_spreadsheet", { file: "export.xlsx" })).answer.formulasWithoutResult).toEqual([`${seen.sheet}!C2`]);
  expect(await refusal("import_accounts", { ...from, source_sheet: seen.sheet })).toContain("formula without a saved result");
});

test("a long sheet comes in parts", async () => {
  writeFileSync(at("long.csv"), Array.from({ length: 3_000 }, (_, row) => `${row},"${"x".repeat(20)}"`).join("\n"));
  const first = (await call("read_spreadsheet", { file: "long.csv" })).answer;
  const next = (await call("read_spreadsheet", { file: "long.csv", first_row: first.nextRow })).answer;
  expect(next.rows[0]).toMatchObject({ row: first.rows.at(-1).row + 1, A: String(first.rows.length) });
});

test("an import that isn't clear changes nothing", async () => {
  const args = { workbook: book, sheet: "Actuals", source: "actuals.csv", ...FROM_CSV };
  const [revenue, costs] = FROM_CSV.blocks as [object, object];
  const wrong: [object, string][] = [
    [{ blocks: [revenue, { ...costs, first_row: 8 }] }, "Row 8 is in two blocks."],
    [{ blocks: [{ ...costs, last_row: 40 }] }, "which has 13 rows"],
    [{ periods: [PERIODS[0], { name: "Feb 2026", column: "C" }] }, "same column"],
    [{ periods: [PERIODS[0], { name: "jan 2026", column: "D" }] }, "same name"],
    [{ periods: [{ name: "Total", column: "F" }] }, "can't be the name"],
    [{ periods: [{ name: "Jan 2026", column: "K" }] }, "Column K is empty"],
    [{ periods: [{ name: "Jan 2026", column: "B" }] }, "isn't clearly an amount"],
  ];
  for (const [change, message] of wrong) expect(await refusal("import_accounts", { ...args, ...change })).toContain(message);
  writeFileSync(at("actuals.csv"), ACTUALS.replace(",Total income", ",Gross result"));
  expect(await refusal("import_accounts", args)).toContain("Row 8 (Gross result) has amounts but no code");
  writeFileSync(at("actuals.csv"), ACTUALS.replace('"100,000.00"', '"100,000.00 Cr"'));
  expect(await refusal("import_accounts", args)).toContain('CSV!C6 says "100,000.00 Cr"');
});

test("cells keep their formulas and their kind of content", async () => {
  for (const sheet of ["Actuals", "Budget"]) await call("write_accounts", { workbook: book, sheet, periods: ["Jan 2026", "Feb 2026"], accounts: BUDGET });
  await call("compare_accounts", { workbook: book });
  const wrong: [string, string | number, string][] = [
    ["Variance!D2", 5, "has a formula"],
    ["Variance!I2", "=1+1", "formulas can't be written there"],
    ["Actuals!D2", "5", "needs a number"],
    ["Actuals!C2", "Income", "needs one of these types"],
    ["Inputs!B6", -1, "zero or more"],
    ["Nowhere!A1", 1, "no sheet called Nowhere"],
  ];
  // The first cell is fine, so this also shows that nothing is half done.
  for (const [cell, value, message] of wrong) expect(await refusal("change_workbook", { workbook: book, operations: [set("Inputs!B3", "Changed"), set(cell, value)] })).toContain(message);
  const { answer } = await call("change_workbook", { workbook: book, operations: [set("Actuals!D2", 150_000)] });
  expect(answer.changed).toEqual(expect.arrayContaining([{ cell: "Actuals!D2", before: 110_000, after: 150_000 }, { cell: "Variance!F2", before: 0, after: 40_000 }]));
  expect(answer.report.marked).toMatchObject([{ label: "Sales, net", variance: 40_000 }]);
});

test("a workbook with something that can't be kept is left alone", async () => {
  const parts = unpack(new Uint8Array(readFileSync(at(book))));
  writeFileSync(at(book), pack({ ...parts, "xl/threadedComments/threadedComment1.xml": strToU8("<x/>"), "xl/vbaProject.bin": strToU8("x") }));
  expect(await refusal("change_workbook", { workbook: book, operations: [set("Inputs!B3", "Changed")] })).toContain("would lose its comment threads, macros");
  // Rows change in the file itself, so nothing gets lost.
  await call("change_workbook", { workbook: book, operations: [{ do: "insert", lines: "Actuals!4:5" }] });
  expect(Object.keys(unpack(new Uint8Array(readFileSync(at(book)))))).toEqual(expect.arrayContaining(["xl/vbaProject.bin", "xl/threadedComments/threadedComment1.xml"]));
  const types = strFromU8(parts["[Content_Types].xml"]!).replace("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml", "application/vnd.ms-excel.sheet.macroEnabled.main+xml");
  writeFileSync(at("book.xlsm"), pack({ ...parts, "[Content_Types].xml": strToU8(types) }));
  expect(await refusal("change_workbook", { workbook: "book.xlsm", operations: [set("Inputs!B3", "Changed")] })).toMatch(/would lose its .*macro/);
  expect((await call("change_workbook", { workbook: "book.xlsm", operations: [{ do: "delete", lines: "Actuals!4:4" }] })).isError).toBe(false);
  expect((await call("compare_accounts", { workbook: "old.xls" })).text).toContain("Only an .xlsx or .xlsm workbook");
  writeFileSync(at("other.xlsx"), readFileSync(new URL("../public/blank.xlsx", import.meta.url)));
  expect((await call("read_report", { workbook: "other.xlsx" })).text).toContain("wasn't made here");
});

test("a subtotal with the code of its heading isn't imported as an account", async () => {
  // This is how Digits exports a profit and loss.
  const rows = [" ,EXPENSES,", "61000,   Payroll,", "61100,       Salaries,500", "61000,   Total Payroll,500", "62000,   Total Energies fuel,40", "60000,TOTAL EXPENSES,540", " ,OTHER EXPENSES,", "94000,   Taxes,10"];
  writeFileSync(at("export.csv"), rows.join("\n"));
  const blocks = [{ type: "Cost", first_row: 1, last_row: 6 }, { type: "Other cost", first_row: 7, last_row: 8 }];
  const { answer } = await call("import_accounts", { workbook: book, sheet: "Actuals", source: "export.csv", code_column: "A", account_column: "B", periods: [{ name: "Jun 2025", column: "C" }], blocks });
  expect(answer).toMatchObject({ accountsWritten: 3, totalsWritten: { Cost: { "Jun 2025": 540 }, "Other cost": { "Jun 2025": 10 } } });
  expect(answer.skipped).toEqual(expect.arrayContaining([{ row: 4, label: "Total Payroll", reason: "a total" }, { row: 6, label: "TOTAL EXPENSES", reason: "a total" }]));
});

test("compares with last year when there is no budget", async () => {
  const yearly = "yearly.xlsx";
  rmSync(at(yearly), { force: true });
  await call("start_comparison", { against: "last_year", save_as: yearly, company: "Example Trading", period: "January and February 2026", currency: "MYR" });
  await call("import_accounts", { workbook: yearly, sheet: "Actuals", source: "actuals.csv", ...FROM_CSV });
  const other = await call("write_accounts", { workbook: yearly, sheet: "Budget", periods: ["Jan 2026", "Feb 2026"], accounts: BUDGET });
  expect(other).toMatchObject({ isError: true, text: expect.stringContaining("It compares Actuals with Last year.") });
  const same = await call("write_accounts", { workbook: yearly, sheet: "Last year", periods: ["Jan 2026", "Feb 2026"], accounts: BUDGET });
  expect(same.answer.failedChecks).toContainEqual(expect.objectContaining({ title: "Last year has the same periods, one year earlier", cell: "Last year!D1" }));

  await call("write_accounts", { workbook: yearly, sheet: "Last year", periods: ["Jan 2025", "Feb 2025"], accounts: BUDGET });
  const { answer } = await call("compare_accounts", { workbook: yearly });
  expect(answer.report.totals.at(-1)).toEqual({ label: "Operating profit", actual: 75_500.5, "last year": 100_000, variance: -24_499.5 });
  expect(answer.failedChecks.map(({ title }: { title: string }) => title)).toEqual(["Every marked variance is explained"]);
  const changed = await call("change_workbook", { workbook: yearly, operations: [set("Last year!D2", 111_000)] });
  expect(changed.answer.report.totals[0]).toMatchObject({ "last year": 241_000 });
  expect((await call("create_document", { workbook: yearly, save_as: "yearly.docx" })).isError).toBe(false);
  const text = JSON.stringify(readFigures(new Uint8Array(readFileSync(at("yearly.docx")))));
  expect(text).toContain("worse than last year");
  expect(text).not.toMatch(/budget/i);
});

test("figures named in any workbook end up in a memo, and importing again asks to check them", async () => {
  const plain = applyEdit(engine, new Uint8Array(readFileSync(new URL("../public/blank.xlsx", import.meta.url))), (workbook) => {
    const sheet = workbook.getSheet(0);
    write(sheet, 0, 0, "Headcount");
    write(sheet, 0, 1, "=40+2");
  });
  // Macros would be lost if the engine saved this workbook.
  writeFileSync(at("team.xlsm"), pack({ ...unpack(plain), "xl/vbaProject.bin": strToU8("x") }));
  const named = await call("change_workbook", { workbook: "team.xlsm", operations: [name("Headcount", "Sheet1!B1")] });
  expect(named.answer).toEqual({ saved: at("team.xlsm"), changed: [], warnings: [], figures: [{ name: "Headcount", cells: "Sheet1!B1", value: "42" }] });
  expect(Object.keys(unpack(new Uint8Array(readFileSync(at("team.xlsm")))))).toContain("xl/vbaProject.bin");

  expect((await call("create_document", { workbook: "team.xlsm", save_as: "team.docx" })).answer).toMatchObject({ linked: 1 });
  expect(readFigures(new Uint8Array(readFileSync(at("team.docx"))))).toEqual([["fig_Headcount", "42"]]);
  rmSync(at("team.docx"));

  const wrong: [object, string][] = [
    [name("%", "Sheet1!B1"), "can't be the name"],
    [name("Headcount", "B1"), "isn't a block of cells"],
    [name("Headcount", "Other!B1"), "no sheet called Other"],
    [name("Headcount", "Sheet1!H9"), "is empty"],
    [name("Unknown", null), "no figure called Unknown"],
  ];
  for (const [operation, message] of wrong) expect((await call("change_workbook", { workbook: "team.xlsm", operations: [operation] })).text).toContain(message);
  expect((await call("change_workbook", { workbook: "team.xlsm", operations: [name("headcount", null)] })).answer.figures).toEqual([]);

  await call("import_accounts", { workbook: book, sheet: "Actuals", source: "actuals.csv", ...FROM_CSV });
  await call("change_workbook", { workbook: book, operations: [name("January sales", "Actuals!D2")] });
  const { answer } = await call("import_accounts", { workbook: book, sheet: "Actuals", source: "actuals.csv", ...FROM_CSV });
  expect(answer.figuresToCheck).toEqual([{ name: "January sales", cells: "Actuals!D2", value: "100,000" }]);
});
