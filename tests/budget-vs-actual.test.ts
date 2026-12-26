import { readFileSync } from "node:fs";
import { initWasm } from "@extend-ai/react-xlsx/vanilla";
import { beforeAll, expect, test } from "vitest";
import { budgetVsActual as job } from "../src/jobs/budget-vs-actual.ts";
import { applyEdit, compareWorkbooks, type Edit, type Engine, readNumber, readText, setContent, type Workbook, write } from "../src/lib/workbook.ts";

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

const failed = (bytes: Uint8Array) => inspect(bytes, job.checks).filter(({ passed }) => !passed).map(({ detail }) => detail);

test("starts with the sample sheets and nothing compared", () => {
  expect(inspect(start, (workbook) => workbook.sheetNames)).toEqual(["Inputs", "Actuals", "Budget"]);
  expect(inspect(start, job.report)).toBeNull();
});

test("compares with formulas, signed so that positive is better", () => {
  const report = inspect(run(command("compare")), job.report)!;
  const line = (label: string) => report.lines.find((item) => item.label === label);
  expect(line("Subscriptions")).toMatchObject({ actual: 1_261_700, base: 1_237_000, variance: 24_700, flagged: false });
  expect(line("Services")).toMatchObject({ variance: -44_300, flagged: true });
  expect(line("Marketing")).toMatchObject({ variance: -33_000, flagged: true });
  expect(line("Travel")).toMatchObject({ variance: 12_700, flagged: true });
  expect(line("Recruitment")).toMatchObject({ base: 0, variance: -23_800, flagged: true });
  expect(report.totals.map(({ label, variance }) => [label, variance])).toEqual([
    ["Total revenue", -19_600],
    ["Total costs", -64_800],
    ["Operating profit", -84_400],
  ]);
});

test("the comparison follows the source sheets and the limits", () => {
  const changed = run(command("compare"), (workbook) => {
    write(workbook.getSheetByName("Actuals"), 1, 3, 500_000);
    write(workbook.getSheetByName("Inputs"), 5, 1, 40_000);
  });
  const lines = inspect(changed, job.report)!.lines;
  expect(lines.find(({ label }) => label === "Subscriptions")).toMatchObject({ variance: 112_700, flagged: true });
  expect(lines.find(({ label }) => label === "Marketing")?.flagged).toBe(false);
});

test("a preview lists what the change writes and leaves the workbook alone", () => {
  const before = start.slice();
  const changes = compareWorkbooks(engine, start, run(command("compare")));
  expect(new Set(changes.map(({ sheet }) => sheet))).toEqual(new Set(["Variance"]));
  expect(changes.find(({ row, col }) => row === 2 && col === 5)).toMatchObject({ before: null, after: -44_300, shown: "(44,300)" });
  expect(start).toEqual(before);
});

test("comments state the figures and leave the reason open", () => {
  const bytes = run(command("compare"), command("comments"));
  const comments = Object.fromEntries(inspect(bytes, job.report)!.lines.map(({ label, comment }) => [label, comment]));
  expect(comments.Marketing).toBe("USD 33,000 over budget, with the widest gap in Mar 2026. Reason: ");
  expect(comments.Travel).toBe("USD 12,700 under budget, with the widest gap in Feb 2026. Reason: ");
  expect(comments.Recruitment).toBe("USD 23,800 spent without a budget. Reason: ");
  expect(comments.Rent).toBe("");
  expect(failed(bytes)).toContain("Services still needs a reason.");
});

test("comparing again keeps written comments", () => {
  const bytes = run(command("compare"), (workbook) => write(workbook.getSheetByName("Variance"), 2, 8, "Two projects slipped."), command("compare"));
  expect(inspect(bytes, (workbook) => readText(workbook.getSheetByName("Variance"), 2, 8))).toBe("Two projects slipped.");
});

test("checks find the missing budget, a repeated code and an uncovered account", () => {
  expect(failed(start)).toEqual(["Recruitment (6500) has no budget line.", "Compare the actuals with the budget first."]);
  const addLine = (code: string): Edit => (workbook) => {
    const sheet = workbook.getSheetByName("Budget");
    [code, "New line", "Cost", 100, 100, 100].forEach((content, col) =>
      write(sheet, 10, col, content, col === 0 ? { numberFormat: { formatString: "@" } } : undefined),
    );
  };
  expect(failed(run(addLine("6400")))).toContain("6400 is repeated on Budget.");
  expect(failed(run(command("compare"), addLine("6900")))).toContain("New line is missing from the Variance sheet. Compare again.");
});

test("the profit check notices an overwritten formula", () => {
  const bytes = run(command("compare"), (workbook) => write(workbook.getSheetByName("Variance"), 2, 5, 0));
  expect(failed(bytes)).toContain("The sheet shows -40,100, the sources give -84,400.");
  expect(inspect(bytes, (workbook) => readNumber(workbook.getSheetByName("Variance"), 2, 5))).toBe(0);
});

test("a downloaded workbook is recognized again, another one isn't", () => {
  expect(inspect(run(command("compare")), job.recognizes)).toBe(true);
  expect(inspect(readFileSync("public/blank.xlsx"), job.recognizes)).toBe(false);
});

test("typed inputs keep their format and never become formulas", () => {
  const bytes = run(command("compare"), setContent("Inputs", 2, 1, "=1+1"), setContent("Inputs", 6, 1, 0.5));
  const inputs = inspect(bytes, (workbook) => {
    const sheet = workbook.getSheetByName("Inputs");
    return [readText(sheet, 2, 1), sheet.getFormattedValueAt(6, 1), sheet.getFormulaAt(2, 1)];
  });
  expect(inputs).toEqual(["=1+1", "50.0%", undefined]);
});

test("a total or a note beside the months isn't added to the amounts", () => {
  const changed = run((workbook) => {
    const sheet = workbook.getSheetByName("Actuals");
    write(sheet, 0, 6, "Total");
    write(sheet, 1, 6, 1_261_700);
    write(sheet, 1, 8, 999);
  }, command("compare"));
  expect(inspect(changed, job.report)!.lines.find(({ label }) => label === "Subscriptions")).toMatchObject({ actual: 1_261_700 });
  expect(failed(changed).some((detail) => detail.startsWith("The sheet shows"))).toBe(false);
});

test("interest and tax come below operating profit", () => {
  const add = (sheet: string, row: number, ...cells: (string | number)[]) => (workbook: Workbook) => cells.forEach((content, col) => write(workbook.getSheetByName(sheet), row, col, content));
  const edits = [add("Actuals", 11, "9000", "Interest received", "Other income", 500, 0, 0), add("Actuals", 12, "9100", "Tax", "other cost", 9_000, 0, 0), add("Budget", 10, "9100", "Tax", "Other cost", 7_000, 0, 0)];
  const changed = run(...edits, command("compare"));
  const report = inspect(changed, job.report)!;
  expect(report.totals.map(({ label, actual, variance }) => [label, actual, variance])).toEqual([
    ["Total revenue", 1_487_400, -19_600],
    ["Total costs", 1_380_300, -64_800],
    ["Operating profit", 107_100, -84_400],
    ["Other income", 500, 500],
    ["Other costs", 9_000, -2_000],
    ["Net profit", 98_600, -85_900],
  ]);
  expect(failed(changed).join()).not.toMatch(/the sources give|no total includes/);
  const { figures, slides } = job.publish(report);
  expect(figures.fig_headline!.content).toBe("Net profit is 85,900 worse than budget (-46.6%)");
  expect(slides.slides.find((slide) => slide.type === "figures")).toMatchObject({ items: [{ label: "Total revenue" }, { label: "Total costs" }, { label: "Operating profit" }, { label: "Net profit" }] });
});

test("an account without a known type is reported", () => {
  expect(failed(run((workbook) => write(workbook.getSheetByName("Budget"), 1, 2, "Sales")))).toContainEqual(expect.stringContaining('Subscriptions is "Sales" on Budget, so no total includes it.'));
});
