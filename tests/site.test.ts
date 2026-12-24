import { readFileSync } from "node:fs";
import { initWasm } from "@extend-ai/react-xlsx/vanilla";
import { beforeAll, expect, test } from "vitest";
import { LIMITS, reportOf, SAMPLE } from "../site/src/demo/model.ts";
import { budgetVsActual as job } from "../src/jobs/budget-vs-actual.ts";
import { applyEdit, type Edit, type Engine, type Workbook, write } from "../src/lib/workbook.ts";

let engine: Engine;
beforeAll(async () => {
  engine = await initWasm(readFileSync("src/engine/duke_sheets.wasm"));
});

const compare = job.commands.find(({ id }) => id === "compare")!.edit;
const comment: Edit = (workbook) => SAMPLE.forEach(({ comment }, index) => comment && write(workbook.getSheetByName("Variance"), index + 1, 8, comment));

function inspect<T>(edits: Edit[], look: (workbook: Workbook) => T): T {
  const bytes = edits.reduce<Uint8Array>((file, edit) => applyEdit(engine, file, edit), readFileSync("public/blank.xlsx"));
  const workbook = engine.Workbook.fromBytes(bytes);
  workbook.calculate();
  try {
    return look(workbook);
  } finally {
    workbook.free();
  }
}

test("the demo on the marketing page gives the same report as the app", () => {
  expect(reportOf(SAMPLE)).toEqual(inspect([job.create, compare, comment], job.report));
});

test("the demo still agrees after an amount and a limit change", () => {
  const changed = SAMPLE.map((account) => (account.code === "4100" ? { ...account, amounts: [96_000, 71_400, 96_300] } : account));
  const edit: Edit = (workbook) => {
    write(workbook.getSheetByName("Actuals"), 2, 5, 96_300);
    write(workbook.getSheetByName("Inputs"), 5, 1, 20_000);
  };
  expect(reportOf(changed, { ...LIMITS, amount: 20_000 })).toEqual(inspect([job.create, compare, comment, edit], job.report));
});

test("the page shows the checks as the app words them", () => {
  const page = readFileSync("site/index.html", "utf8").replaceAll(/\s+/g, " ");
  for (const { title, detail } of inspect([job.create, compare, comment], job.checks)) {
    expect(page).toContain(title);
    expect(page).toContain(detail);
  }
});
