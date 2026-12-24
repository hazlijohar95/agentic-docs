import { readFileSync } from "node:fs";
import { initWasm } from "@extend-ai/react-xlsx/vanilla";
import { expect, test } from "vitest";
import { applyEdit, findDifferences, readValue, write } from "../src/lib/workbook.ts";

const engine = await initWasm(readFileSync("src/engine/duke_sheets.wasm"));

test("newer functions and formulas that fill several cells survive saving and reopening", () => {
  const formulas = ["=LET(x,SUM(A:A),x*2)", "=XLOOKUP(2,A:A,A:A)", "=SORT(A1:A3)", "=SUM(IF(A1:A3>1,A1:A3))", '=TEXTJOIN("-",TRUE,A1:A3)', "=MAP(A1:A3,LAMBDA(v,v*10))"];
  const bytes = applyEdit(engine, readFileSync("public/blank.xlsx"), (workbook) => {
    const sheet = workbook.getSheet(0);
    [3, 1, 2].forEach((value, row) => write(sheet, row, 0, value));
    formulas.forEach((formula, index) => write(sheet, 0, index + 2, formula));
  });
  // Twice, because the first reopening could already have changed how a formula is stored.
  const workbook = engine.Workbook.fromBytes(applyEdit(engine, bytes, () => {}));
  expect(findDifferences(workbook)).toEqual([]);
  const sheet = workbook.getSheet(0);
  expect(formulas.map((_, index) => sheet.getFormulaAt(0, index + 2))).toEqual(formulas);
  expect([0, 1, 2].map((row) => [2, 3, 4, 5, 6, 7].map((col) => readValue(sheet, row, col)))).toEqual([
    [12, 2, 1, 5, "3-1-2", 30],
    [null, null, 2, null, null, 10],
    [null, null, 3, null, null, 20],
  ]);
});
