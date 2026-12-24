import { readFileSync } from "node:fs";
import { initWasm } from "@extend-ai/react-xlsx/vanilla";
import { expect, test } from "vitest";
import { budgetVsActual } from "../src/jobs/budget-vs-actual.ts";
import { applyEdit, findDifferences } from "../src/lib/workbook.ts";

const engine = await initWasm(readFileSync("src/engine/duke_sheets.wasm"));

test("agrees with the results saved for whole columns and LET", () => {
  // Holds the results Excel gives for =SUM(B:B), =B1+B2, =LET(x,2,x*3), =B1*2 and =SUM(B1:B2).
  expect(findDifferences(engine.Workbook.fromBytes(readFileSync("tests/fixtures/whole-column.xlsx")))).toEqual([]);
});

test("reports a result that differs from the saved one and no others", () => {
  // The same workbook, saved with 31 for =SUM(B:B).
  expect(findDifferences(engine.Workbook.fromBytes(readFileSync("tests/fixtures/wrong-result.xlsx")))).toEqual([
    { sheet: "S", row: 0, col: 0, saved: 31, here: 30 },
  ]);
});

test("finds no difference in a workbook the app made", () => {
  const edits = [budgetVsActual.create, ...budgetVsActual.commands.map(({ edit }) => edit)];
  const bytes = edits.reduce<Uint8Array>((current, edit) => applyEdit(engine, current, edit), readFileSync("public/blank.xlsx"));
  expect(findDifferences(engine.Workbook.fromBytes(bytes))).toEqual([]);
});
