import { readFileSync } from "node:fs";
import { initWasm } from "@extend-ai/react-xlsx/vanilla";
import { beforeAll, expect, test } from "vitest";
import { jobs } from "../src/jobs/index.ts";
import { yearLater, yearOnYear as job } from "../src/jobs/year-on-year.ts";
import { applyEdit, type Edit, type Engine, readText, type Workbook, write } from "../src/lib/workbook.ts";

let engine: Engine;
let start: Uint8Array;

beforeAll(async () => {
  engine = await initWasm(readFileSync("src/engine/duke_sheets.wasm"));
  start = applyEdit(engine, readFileSync("public/blank.xlsx"), job.create);
});

const command = (id: string) => job.commands.find((item) => item.id === id)!.edit;
const run = (...edits: Edit[]) => edits.reduce((bytes, edit) => applyEdit(engine, bytes, edit), start);

function inspect<T>(bytes: Uint8Array, look: (workbook: Workbook) => T): T {
  const workbook = engine.Workbook.fromBytes(bytes);
  workbook.calculate();
  try {
    return look(workbook);
  } finally {
    workbook.free();
  }
}
const failed = (bytes: Uint8Array) => inspect(bytes, job.checks).filter(({ passed }) => !passed).map(({ title }) => title);

test("compares with last year, and an opened file is recognised as that", () => {
  const compared = run(command("compare"));
  expect(inspect(compared, (workbook) => jobs.find((item) => item.recognizes(workbook))?.id)).toBe("year-on-year");
  expect(inspect(compared, job.report)!.totals).toEqual([
    { label: "Total revenue", actual: 1_487_400, base: 1_291_600, variance: 195_800 },
    { label: "Total costs", actual: 1_380_300, base: 1_149_300, variance: -231_000 },
    { label: "Operating profit", actual: 107_100, base: 142_300, variance: -35_200 },
  ]);
  expect(failed(compared)).toEqual(["Every actual account is in last year too", "Every marked variance is explained"]);
});

test("never speaks of a budget", () => {
  const bytes = run(command("compare"), command("comments"));
  const { figures, document, slides } = job.publish(inspect(bytes, job.report)!);
  expect(figures.fig_headline!.content).toBe("Operating profit is 35,200 worse than last year (-24.7%)");
  expect(document.fileName).toBe("This year vs last year memo.docx");
  const comment = inspect(bytes, (workbook) => readText(workbook.getSheetByName("Variance"), 1, 8));
  expect(comment).toBe("USD 215,600 more than last year, with the widest gap in Mar 2026. Reason: ");
  const told = [figures, document, slides, inspect(bytes, job.checks), job.inputs, job.commands.map(({ title, detail }) => [title, detail])];
  expect(JSON.stringify(told)).not.toMatch(/budget/i);
});

test("the periods have to be one year apart", () => {
  const heading = (text: string): Edit => (workbook) => write(workbook.getSheetByName("Last year"), 0, 3, text);
  const title = "Last year has the same periods, one year earlier";
  expect(failed(run(heading("Jan 2026")))).toContain(title);
  expect(failed(run(heading("Apr 2025")))).toContain(title);
  expect(failed(run(heading("jan 2025")))).not.toContain(title);
});

test.each([
  ["Jan 2025", "Jan 2026"],
  ["Jun '25", "Jun '26"],
  ["Jan-25", "Jan-26"],
  ["September 25", "September 26"],
  ["FY25", "FY26"],
  ["FY2025", "FY2026"],
  ["2024/25", "2025/26"],
  ["Q1 2025", "Q1 2026"],
  ["2025-01", "2026-01"],
  ["31/12/2025", "31/12/2026"],
  ["Week 25", "Week 25"],
  ["January", "January"],
])("one year after %s is %s", (period, later) => {
  expect(yearLater(period)).toBe(later);
});
