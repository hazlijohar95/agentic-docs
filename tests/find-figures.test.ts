import { readFileSync } from "node:fs";
import { initWasm } from "@extend-ai/react-xlsx/vanilla";
import { beforeAll, expect, test } from "vitest";
import { publishNamed } from "../src/jobs/named-publication.ts";
import { type Operation, OperationError, runOperations } from "../src/jobs/operations.ts";
import { describeAbout, findAbout, findFigures } from "../src/lib/find-figures.ts";
import { addressOfCells, readNamedFigures, referenceTo } from "../src/lib/named-figures.ts";
import { createSample, SAMPLE_COMPANY } from "../src/lib/sample.ts";
import { applyEdit, type Edit, type Engine, type Workbook, write } from "../src/lib/workbook.ts";

const BLANK = new Uint8Array(readFileSync(new URL("../public/blank.xlsx", import.meta.url)));
let engine: Engine;
beforeAll(async () => {
  engine = await initWasm(readFileSync(new URL("../src/engine/duke_sheets.wasm", import.meta.url)));
});

function read<T>(bytes: Uint8Array, use: (workbook: Workbook) => T): T {
  const workbook = engine.Workbook.fromBytes(bytes);
  try {
    workbook.calculate();
    return use(workbook);
  } finally {
    workbook.free();
  }
}
const make = (edit: Edit) => applyEdit(engine, BLANK, edit);
const sheet = (rows: (string | number | null)[][], name = "Data"): Edit => (workbook) => {
  workbook.addSheet(name);
  rows.forEach((row, at) => row.forEach((content, col) => content !== null && write(workbook.getSheetByName(name), at, col, content)));
};
const found = (bytes: Uint8Array) => read(bytes, findFigures).map(({ label, cells, content, isLikely }) => [label, addressOfCells(cells), Array.isArray(content) ? content.length : content, isLikely]);

test("finds the results and the table of the sample", () => {
  const sample = make(createSample);
  expect(found(sample)).toEqual([
    ["Sales", "Sales!A5:E9", 5, true],
    ["Coffee", "Sales!E6", "133,700", false],
    ["Tea", "Sales!E7", "55,300", false],
    ["Pastries", "Sales!E8", "41,800", false],
    ["Total sales", "Sales!E9", "230,800", true],
    ["Net profit", "Sales!B12", "89,500", true],
    ["Net margin", "Sales!B13", "38.8%", true],
  ]);
  expect(read(sample, findAbout)).toEqual({ company: SAMPLE_COMPANY, period: "January to March 2026", currency: "USD" });
});

test("one step names them all, and the memo carries what the workbook is about", () => {
  const sample = make(createSample);
  const figures = read(sample, findFigures).filter(({ isLikely }) => isLikely);
  const operations = figures.map(({ key, cells }): Operation => ({ do: "name_figure", name: key, cells: referenceTo(cells) }));
  const named = runOperations(engine, sample, operations, { job: null, by: "person" });
  const strip = ({ key, label, cells, content }: { key: string; label: string; cells: unknown; content: unknown }) => ({ key, label, cells, content });
  // What goes in the memo right away has to be what the saved workbook says later.
  expect(read(named, readNamedFigures).map(strip)).toEqual(figures.map(strip));
  const { document } = publishNamed("Sample sales.xlsx", figures, describeAbout({ company: "Acme", period: " ", currency: "USD" }));
  expect(document.blocks[1]).toEqual({ type: "subtitle", text: "Acme · Amounts in USD" });
  expect(publishNamed("Sample sales.xlsx", figures).document.blocks[1]).toEqual({ type: "subtitle", text: "Figures from Sample sales.xlsx" });
  const broken: Operation[] = [...operations, { do: "name_figure", name: "Empty", cells: "Sales!Z90" }];
  expect(() => runOperations(engine, sample, broken, { job: null, by: "person" })).toThrow(new OperationError(`Step ${broken.length} of ${broken.length} can't be done, so nothing was changed. Sales!Z90 is empty.`));
});

test("reads titles above a table, and headings aren't taken for a period", () => {
  const book = make(sheet([["Harbour Trading Sdn Bhd"], ["For the year ended 31 December 2025 (MYR)"], [], ["Statement"], ["", "Jan 2025", "Feb 2025"], ["Revenue", 10, 20], ["Total", "=B6", "=C6"]]));
  expect(read(book, findAbout)).toEqual({ company: "Harbour Trading Sdn Bhd", period: "For the year ended 31 December 2025 (MYR)", currency: "MYR" });
  expect(found(book)).toEqual([["Statement", "Data!A5:C7", 3, true], ["Total Feb 2025", "Data!C7", "20", true]]);
  expect(read(make(sheet([["Item", "Jan 2025", "Feb 2025"], ["TOTAL IN ALL", 1, 2]])), findAbout)).toEqual({ company: "", period: "", currency: "" });
});

test("offers nothing where nothing stands out, and never an error", () => {
  expect(found(BLANK)).toEqual([]);
  expect(found(make(sheet([["Name", "City"], ["A", "B"], ["C", "D"]])))).toEqual([]);
  expect(found(make(sheet([["Total", "=1/0"]])))).toEqual([]);
  const long = make(sheet([["Name", "Amount"], ...Array.from({ length: 60 }, (_, index) => [`Row ${index}`, index])]));
  expect(found(long)).toEqual([]);
});

test("the same label on two sheets gets two names", () => {
  const book = make((workbook) => {
    sheet([["Total", "=1+1"]], "North")(workbook);
    sheet([["Total", "=2+2"]], "South")(workbook);
  });
  expect(found(book).map(([label, cells]) => [label, cells])).toEqual([["Total North", "North!B1"], ["Total", "South!B1"]]);
});
