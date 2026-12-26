import { readFileSync } from "node:fs";
import { initWasm } from "@extend-ai/react-xlsx/vanilla";
import { beforeAll, expect, test } from "vitest";
import { z } from "zod";
import { describeChanges } from "../src/ai/outline.ts";
import { budgetVsActual } from "../src/jobs/budget-vs-actual.ts";
import { Operation, OperationError, parseOperations, previewOperations, runOperations, structuresOf, toOperation } from "../src/jobs/operations.ts";
import { readNamedFigures } from "../src/lib/named-figures.ts";
import { reverse, type Structure } from "../src/lib/structure.ts";
import { applyEdit, type Engine, findDifferences, readValue, type Workbook, write } from "../src/lib/workbook.ts";
import { pack, unpack } from "../src/office/package.ts";
import { strToU8 } from "fflate";

let engine: Engine;
let blank: Uint8Array;
let sales: Uint8Array;
beforeAll(async () => {
  engine = await initWasm(readFileSync(new URL("../src/engine/duke_sheets.wasm", import.meta.url)));
  blank = new Uint8Array(readFileSync(new URL("../public/blank.xlsx", import.meta.url)));
  sales = run(blank, [
    { do: "add_sheet", name: "Q1 sales" },
    { do: "write", at: "'Q1 sales'!A1", rows: [["Region", "Amount"], ["North", 100], ["South", 50], ["Total", "=SUM(B2:B3)"]] },
  ]);
});

const program = { job: null, by: "program" } as const;
const run = (bytes: Uint8Array, operations: Operation[], options: Parameters<typeof runOperations>[3] = program) => runOperations(engine, bytes, operations, options);
function reason(bytes: Uint8Array, operations: Operation[], options?: Parameters<typeof runOperations>[3]): string {
  try {
    run(bytes, operations, options);
  } catch (error) {
    if (error instanceof OperationError) return error.message;
    throw error;
  }
  return "";
}
function opened<T>(bytes: Uint8Array, use: (workbook: Workbook) => T): T {
  const workbook = engine.Workbook.fromBytes(bytes);
  try {
    expect(findDifferences(workbook)).toEqual([]);
    return use(workbook);
  } finally {
    workbook.free();
  }
}

test("builds a sheet in one go: cells, formulas, formats, rows and a figure", () => {
  const built = run(sales, [
    { do: "insert", lines: "'Q1 sales'!4:4" },
    { do: "write", at: "'Q1 sales'!A4", rows: [["West", 25.5], ["All", null]] },
    { do: "write", at: "'Q1 sales'!B5", rows: [["=SUM(B2:B4)"]] },
    { do: "format", cells: "'Q1 sales'!B2:B5", number_format: "#,##0.00", bold: true },
    { do: "name_figure", name: "Total sales", cells: "'Q1 sales'!B5" },
  ]);
  opened(built, (workbook) => {
    const sheet = workbook.getSheetByName("Q1 sales");
    expect(Array.from({ length: 5 }, (_, row) => [readValue(sheet, row, 0), readValue(sheet, row, 1)])).toEqual([["Region", "Amount"], ["North", 100], ["South", 50], ["West", 25.5], ["All", 175.5]]);
    expect(readNamedFigures(workbook)).toMatchObject([{ key: "fig_Total_sales", content: "175.50" }]);
    expect(sheet.getCellStyleAt(4, 1).font.bold).toBe(true);
  });
});

test("a preview shows what changes and not what only moved", () => {
  const { steps, changes } = previewOperations(engine, sales, [{ do: "insert", lines: "'Q1 sales'!2:3" }, { do: "write", at: "'Q1 sales'!A2", rows: [["East", 10]] }, { do: "delete", lines: "'Q1 sales'!A:A" }], program);
  expect(steps).toEqual(["Insert rows 2 to 3 on Q1 sales", "Write to Q1 sales!A2:B2", "Delete column A on Q1 sales"]);
  // The total starts below the new rows, as in Excel, so it stays the same and only moved.
  expect(changes.filter(({ removed }) => !removed).map(({ row, col, before, after }) => [row, col, before, after])).toEqual([[1, 0, null, 10]]);
  expect(changes.filter(({ removed }) => removed).map(({ before }) => before)).toEqual(["Region", "North", "South", "Total"]);
  const total = previewOperations(engine, sales, [{ do: "write", at: "Q1 sales!B2", rows: [[200]] }], program).changes;
  expect(total.map(({ row, before, after }) => [row, before, after])).toEqual([[1, 100, 200], [3, 150, 250]]);
  expect(previewOperations(engine, sales, [{ do: "write", at: "Sheet1!A1", rows: [["=1+1"]] }, { do: "write", at: "Sheet1!A2", rows: [[null]] }, { do: "format", cells: "Sheet1!A1", bold: false }], program).steps).toEqual(["Write =1+1 in Sheet1!A1", "Empty Sheet1!A2", "Format Sheet1!A1 as not bold"]);
});

test("a preview shows what goes with deleted rows and columns", () => {
  const { changes } = previewOperations(engine, sales, [{ do: "insert", lines: "'Q1 sales'!1:1" }, { do: "delete", lines: "'Q1 sales'!3:3" }], program);
  const [removed, others] = [changes.filter(({ removed }) => removed), changes.filter(({ removed }) => !removed)];
  // Named by the place they had before all of it.
  expect(removed.map(({ row, before, after }) => [row, before, after])).toEqual([[1, "North", null], [1, 100, null]]);
  expect(others.map(({ before, after }) => [before, after])).toEqual([[150, 50]]);
  expect(describeChanges(changes)).toContain('Q1 sales!A2: "North" was deleted with its row or column');
});

test("refuses what would go wrong, says where, and changes nothing", () => {
  const cases: [Operation, string][] = [
    [{ do: "write", at: "B4", rows: [[1]] }, "isn't a block of cells"],
    [{ do: "write", at: "Sales!B4", rows: [[1]] }, "no sheet called Sales. This workbook has: Sheet1, Q1 sales."],
    [{ do: "write", at: "Q1 sales!B4", rows: [[150]] }, "has a formula"],
    [{ do: "write", at: "Q1 sales!C1", rows: [["=SUM("]] }, "isn't a formula"],
    [{ do: "write", at: "Q1 sales!C1", rows: [['="a']] }, "isn't a formula"],
    [{ do: "write", at: "Q1 sales!C1", rows: [["=TOTALLY(1)"]] }, "isn't a formula"],
    [{ do: "write", at: "Q1 sales!C1", rows: [["=Missing!A1"]] }, "cells that don't exist"],
    [{ do: "write", at: "Q1 sales!XFD1", rows: [[1, 2]] }, "A sheet ends at"],
    [{ do: "format", cells: "Q1 sales!A1:Z9999", bold: true }, "up to 20,000 cells"],
    [{ do: "format", cells: "Q1 sales!A1" }, "Say which format"],
    [{ do: "insert", lines: "Q1 sales!B4" }, "isn't whole rows or columns"],
    [{ do: "insert", lines: "Q1 sales!4:B" }, "isn't whole rows or columns"],
    [{ do: "add_sheet", name: "q1 SALES" }, "already exists"],
    [{ do: "run_command", command: "compare" }, "doesn't belong to a job"],
  ];
  for (const [operation, message] of cases) {
    expect(reason(sales, [operation])).toContain(message);
    expect(reason(sales, [{ do: "add_sheet", name: "New" }, operation])).toMatch(/^Step 2 of 2 can't be done, so nothing was changed\. /);
  }
  // A formula may take the place of a formula, and an emptied cell can be filled.
  expect(reason(sales, [{ do: "write", at: "Q1 sales!B4", rows: [["=B2+B3"]] }])).toBe("");
  // A person sees the cell, so typing over a formula is their choice.
  expect(reason(sales, [{ do: "write", at: "Q1 sales!B4", rows: [[150]] }], { job: null, by: "person" })).toBe("");
});

test("text that looks like something else stays text", () => {
  const typed = run(sales, [{ do: "write", at: "Sheet1!A1", rows: [["'=A1", "'007", "'", "it's"]] }]);
  opened(typed, (workbook) => expect([0, 1, 2, 3].map((col) => readValue(workbook.getSheet(0), 0, col))).toEqual(["=A1", "007", null, "it's"]));
});

test("cells that a formula fills and hidden cells of a merge can't be written", () => {
  const spilled = applyEdit(engine, blank, (workbook) => {
    write(workbook.getSheet(0), 0, 0, "=SEQUENCE(3)");
    write(workbook.getSheet(0), 0, 2, "Wide");
    workbook.getSheet(0).mergeCells("C1:D1");
  });
  expect(reason(spilled, [{ do: "write", at: "Sheet1!A2", rows: [[5]] }])).toContain("is filled by a formula in another cell");
  expect(reason(spilled, [{ do: "write", at: "Sheet1!C1", rows: [["Title", "x"]] }])).toContain("hidden inside a merged cell");
  expect(reason(spilled, [{ do: "write", at: "Sheet1!C1", rows: [["Title", null]] }])).toBe("");
});

test("a job keeps its layout, and its command is an operation like any other", () => {
  const start = applyEdit(engine, blank, budgetVsActual.create);
  const job = { job: budgetVsActual, by: "program" } as const;
  const { steps, changes } = previewOperations(engine, start, [{ do: "write", at: "Actuals!D2", rows: [[500_000]] }, { do: "run_command", command: "compare" }], job);
  expect(steps).toEqual(["Write to Actuals!D2", "Compare actuals with budget"]);
  expect(changes.some(({ sheet }) => sheet === "Variance")).toBe(true);
  expect(reason(start, [{ do: "insert", lines: "Actuals!1:1" }], job)).toContain("nothing can be added or deleted there");
  expect(reason(start, [{ do: "write", at: "Actuals!D2", rows: [["n/a"]] }], job)).toContain("needs a number");
  expect(reason(start, [{ do: "write", at: "Inputs!B6", rows: [[null]] }], job)).toContain("zero or more");
  expect(reason(start, [{ do: "run_command", command: "comments" }], job)).toContain("Compare the actuals");
  expect(reason(start, [{ do: "run_command", command: "tidy" }], job)).toContain("This workbook has: compare, comments.");
});

test("what the engine can't keep stays when only the file changes", () => {
  const withMacro = pack({ ...unpack(sales), "xl/vbaProject.bin": strToU8("x") });
  const changed = run(withMacro, [{ do: "insert", lines: "Q1 sales!2:2" }, { do: "name_figure", name: "Total", cells: "Q1 sales!B5" }]);
  expect(Object.keys(unpack(changed))).toContain("xl/vbaProject.bin");
});

test("rows and columns read the same in both forms", () => {
  const changes: Structure[] = [
    { sheet: "Q1 sales", axis: "row", kind: "insert", at: 4, count: 3, like: 4 },
    { sheet: "It's", axis: "col", kind: "insert", at: 27, count: 2, like: 26 },
    { sheet: "Data", axis: "col", kind: "insert", at: 0, count: 1, like: 0 },
    { sheet: "Data", axis: "row", kind: "delete", at: 0, count: 1 },
  ];
  expect(structuresOf(changes.map(toOperation))).toEqual(changes);
  expect(changes.map(toOperation)).toMatchObject([{ lines: "'Q1 sales'!5:7" }, { lines: "'It''s'!AB:AC" }, { lines: "Data!A:A" }, { lines: "Data!1:1" }]);
  expect(reverse(reverse(changes[0]!))).toEqual(changes[0]);
});

test("operations from outside are checked, and have a schema for a model", () => {
  expect(() => parseOperations([])).toThrow(OperationError);
  expect(() => parseOperations([{ do: "write", at: "A!A1", rows: [] }])).toThrow(/at 0\.rows/);
  expect(parseOperations([{ do: "add_sheet", name: "New", extra: 1 }])).toEqual([{ do: "add_sheet", name: "New" }]);
  expect(JSON.stringify(z.toJSONSchema(Operation))).toContain("number_format");
});
