import { initWasm } from "@extend-ai/react-xlsx/vanilla";
import { ACCOUNT_TYPES, type AccountType, budgetVsActual as job, fillLedger, type Inputs, type Line, start } from "../src/jobs/budget-vs-actual.ts";
import type { CellRef } from "../src/jobs/job.ts";
import { calculateAndCompare, nameOf, type Warning } from "../src/jobs/publish.ts";
import { readAmount } from "../src/lib/compare.ts";
import { findLoss } from "../src/lib/loss.ts";
import { type CellContent, type Edit, type Engine, readValue, setContent, sheetNamed, type Workbook } from "../src/lib/workbook.ts";
import { openArchive } from "./archive.ts";
import { asset, reading } from "./office.ts";
import { OfficeError } from "./office-error.ts";
import { columnIndex, columnName, readTables, type Table } from "./table.ts";

export type SourceSheet = "Actuals" | "Budget";

export interface Import {
  /** The sheet to read. Not needed when the file has only one. */
  sheet?: string | undefined;
  /** Column letters. The account names can also be the codes. */
  code: string;
  account: string;
  periods: { name: string; column: string }[];
  /** The rows with accounts, counted from 1. */
  blocks: { type: AccountType; firstRow: number; lastRow: number; reverseSign?: boolean | undefined }[];
}

export type WorkbookTask =
  /** Any Excel or CSV file. */
  | { action: "read"; file: Uint8Array; sheet?: string | undefined; firstRow: number }
  | { action: "start"; inputs: Inputs }
  | { action: "import"; workbook: Uint8Array; sheet: SourceSheet; source: Uint8Array; from: Import }
  | { action: "write"; workbook: Uint8Array; sheet: SourceSheet; periods: string[]; lines: Line[] }
  | { action: "set"; workbook: Uint8Array; cells: { cell: string; value: string | number }[] }
  | { action: "compare" | "report"; workbook: Uint8Array };

export interface WorkbookResult {
  /** The new workbook, or null when the task only reads. */
  file: Uint8Array | null;
  answer: object;
}

/**
 * Everything a program can do with the workbook of a job, as one function from files to files. Numbers only go in: every
 * result is a formula that the engine calculates. Runs in a thread of its own, like `runOffice`.
 */
export async function runWorkbook(task: WorkbookTask): Promise<WorkbookResult> {
  const engine = await initWasm(await asset("src/engine/duke_sheets.wasm"));
  switch (task.action) {
    case "read":
      return { file: null, answer: reading("file", () => readTables(engine, task.file, (tables) => describeTable(tables, task.sheet, task.firstRow))) };
    case "start": {
      const workbook = engine.Workbook.fromBytes(await asset("public/blank.xlsx"));
      try {
        start(task.inputs)(workbook);
        workbook.calculate();
        return { file: workbook.saveXlsxBytes(), answer: {} };
      } finally {
        workbook.free();
      }
    }
    case "import": {
      const { lines, skipped } = reading("source", () => readTables(engine, task.source, (tables) => readLines(pickTable(tables, task.from.sheet), task.from)));
      const periods = task.from.periods.map(({ name }) => name);
      return edit(engine, task.workbook, fill(task.sheet, periods, lines), () => ({ ...summarize(periods, lines), skipped }));
    }
    case "write":
      return edit(engine, task.workbook, fill(task.sheet, task.periods, task.lines), () => summarize(task.periods, task.lines));
    case "set":
      return edit(engine, task.workbook, ...setCells(task.cells));
    case "compare": {
      const command = job.commands.find(({ id }) => id === "compare")!;
      return edit(engine, task.workbook, (workbook) => {
        const reason = command.blocked(workbook);
        if (reason) throw new OfficeError("no_report", reason);
        command.edit(workbook);
      });
    }
    case "report":
      return edit(engine, task.workbook, null);
  }
}

/** Opens a job's workbook, changes it, and answers with what the report says after that. */
function edit(engine: Engine, file: Uint8Array, change: Edit | null, describe: (workbook: Workbook) => object = () => ({})): WorkbookResult {
  return reading("workbook", () => {
    const { bytes, format } = openArchive(file, "workbook");
    if (format !== "xlsx") throw new OfficeError("wrong_file_type", "The workbook has to be an Excel file (.xlsx).");
    const workbook = engine.Workbook.fromBytes(bytes);
    try {
      if (!job.recognizes(workbook)) throw new OfficeError("unknown_job", `This isn't a ${job.title.toLowerCase()} workbook. It has no Inputs, Actuals and Budget sheets.`);
      const warnings = calculateAndCompare(workbook);
      let saved: Uint8Array | null = null;
      if (change) {
        change(workbook);
        workbook.calculate();
        const result = workbook.saveXlsxBytes();
        const lost = findLoss(bytes, () => result);
        if (lost.length) throw new OfficeError("invalid_request", `Saving this workbook here would lose its ${lost.join(", ")}, so it was left alone. Make the change in Excel.`);
        saved = result;
      }
      return { file: saved, answer: { ...describe(workbook), ...describeReport(workbook, warnings) } };
    } finally {
      workbook.free();
    }
  });
}

const cents = (amount: number) => Math.round(amount * 100) / 100;

function describeReport(workbook: Workbook, warnings: Warning[]): object {
  const inputs = Object.fromEntries(job.inputs.map((input) => [input.label, { cell: nameOf(input), value: readValue(workbook.getSheetByName(input.sheet), input.row, input.col) }]));
  const checks = job.checks(workbook).filter(({ passed }) => !passed).map(({ title, detail, cell }) => ({ title, detail, cell: cell && nameOf(cell) }));
  const report = job.problem(workbook) ? null : job.report(workbook);
  return {
    inputs,
    report: report && {
      totals: report.totals.map(({ label, actual, budget, variance }) => ({ label, actual: cents(actual), budget: cents(budget), variance: cents(variance) })),
      accounts: report.lines.length,
      marked: report.lines
        .filter(({ flagged }) => flagged)
        .map(({ label, actual, budget, variance, comment, commentCell }) => ({ label, actual: cents(actual), budget: cents(budget), variance: cents(variance), comment, commentCell: nameOf(commentCell) })),
    },
    failedChecks: checks,
    warnings,
  };
}

/** What was written, to compare with the totals in the source. */
function summarize(periods: string[], lines: Line[]): object {
  const totals = ACCOUNT_TYPES.filter((type) => lines.some((line) => line[2] === type)).map((type) => {
    const amounts = periods.map((period, index) => [period, cents(lines.filter((line) => line[2] === type).reduce((sum, line) => sum + (amountsOf(line)[index] ?? 0), 0))]);
    return [type, Object.fromEntries(amounts)];
  });
  return { accountsWritten: lines.length, totalsWritten: Object.fromEntries(totals) };
}

const TOTAL = /^(sub-?\s?)?total\b\s*/i;
const amountsOf = ([, , , ...amounts]: Line) => amounts;

function fill(sheet: SourceSheet, periods: string[], lines: Line[]): Edit {
  const refuse = (message: string) => new OfficeError("invalid_request", message);
  if (!lines.length) throw refuse("There are no accounts to write.");
  if (new Set(periods.map((name) => name.trim().toLowerCase())).size < periods.length) throw refuse("Two periods have the same name.");
  // The sheet's amounts end at the first heading that is empty or a total.
  const unusable = periods.find((name) => /^(total|$)/i.test(name.trim()));
  if (unusable !== undefined) throw refuse(`"${unusable}" can't be the name of a period.`);
  const uneven = lines.find((line) => amountsOf(line).length !== periods.length);
  if (uneven) throw refuse(`${uneven[1]} has ${amountsOf(uneven).length} amounts for ${periods.length} periods.`);
  const nameless = lines.find(([code, account]) => !code.trim() || !account.trim());
  if (nameless) throw refuse("Every account needs a code and a name.");
  return fillLedger(sheet, periods, lines);
}

function pickTable(tables: Table[], name: string | undefined): Table {
  const table = name === undefined && tables.length === 1 ? tables[0] : tables.find((table) => table.name === name);
  if (!table) throw new OfficeError("invalid_request", `Name one of the sheets: ${tables.map(({ name }) => name).join(", ")}.`);
  return table;
}

function readLines(table: Table, { code, account, periods, blocks }: Import): { lines: Line[]; skipped: object[] } {
  const refuse = (message: string) => new OfficeError("invalid_request", message);
  const [codeCol, accountCol] = [columnIndex(code), columnIndex(account)];
  const amountCols = periods.map(({ column }) => columnIndex(column));
  if (new Set(amountCols).size < amountCols.length) throw refuse("Two periods use the same column.");
  const outside = [codeCol, accountCol, ...amountCols].find((col) => col >= table.cols);
  if (outside !== undefined) throw refuse(`Column ${columnName(outside)} is empty in ${table.name}.`);

  const nameAt = (row: number) => String(table.read(row, accountCol) ?? "").trim();
  // Some exports give a total the code of its heading. An account can start with "Total" too, so only a name that is above it counts.
  const headings = new Map<string, number>();
  for (let row = table.rows - 1; row >= 0; row -= 1) headings.set(nameAt(row).toLowerCase(), row);
  const totalsHeading = (name: string, row: number) => (headings.get(name.replace(TOTAL, "").toLowerCase()) ?? row) < row;

  const lines: Line[] = [];
  const skipped: object[] = [];
  const seen = new Set<number>();
  for (const { type, firstRow, lastRow, reverseSign } of blocks) {
    if (firstRow > lastRow || lastRow > table.rows) throw refuse(`Rows ${firstRow} to ${lastRow} aren't in ${table.name}, which has ${table.rows} rows.`);
    for (let row = firstRow - 1; row < lastRow; row += 1) {
      if (seen.has(row)) throw refuse(`Row ${row + 1} is in two blocks.`);
      seen.add(row);
      const [lineCode, name] = [String(table.read(row, codeCol) ?? "").trim(), nameAt(row)];
      const amounts = amountCols.map((col) => amountAt(table, row, col));
      const hasAmounts = amounts.some((amount) => amount !== null);
      if (!lineCode && !name && !hasAmounts) continue;
      const isTotal = TOTAL.test(name) && (!lineCode || codeCol === accountCol || totalsHeading(name, row));
      if (isTotal || !hasAmounts) skipped.push({ row: row + 1, label: name || lineCode, reason: isTotal ? "a total" : "no amounts" });
      else if (!lineCode) throw refuse(`Row ${row + 1} (${name || "no name"}) has amounts but no code in column ${code}. Leave the row out, or use the column with the names for the codes too.`);
      else lines.push([lineCode, name || lineCode, type, ...amounts.map((amount) => (reverseSign && amount ? -amount : amount))]);
    }
  }
  return { lines, skipped };
}

/** An amount, or null for an empty cell or a dash. Anything else stops the import, because leaving it out would change a total. */
function amountAt(table: Table, row: number, col: number): number | null {
  const cell = nameOf({ sheet: table.name, row, col });
  if (table.isUncalculated(row, col)) throw new OfficeError("invalid_request", `${cell} has a formula without a saved result. Open the file in Excel and save it first.`);
  const value = table.read(row, col);
  if (value === null || typeof value === "number") return value;
  if (/^[-\u2012-\u2015\u2212]$/.test(value)) return null;
  const amount = readAmount(value);
  if (amount === null) throw new OfficeError("invalid_request", `${cell} says "${value.slice(0, 40)}", which isn't clearly an amount.`);
  return amount;
}

const MOST_CHARACTERS = 30_000;

/** The cells of a sheet by row number and column letter, from one row on and as many as fit in an answer. */
function describeTable(tables: Table[], name: string | undefined, firstRow: number): object {
  const table = pickTable(tables, name ?? tables[0]?.name);
  const rows: Record<string, CellContent>[] = [];
  const uncalculated: string[] = [];
  let length = 0;
  let row = firstRow - 1;
  for (; row < table.rows && length < MOST_CHARACTERS; row += 1) {
    const cells: Record<string, CellContent> = {};
    for (let col = 0; col < table.cols; col += 1) {
      const value = table.read(row, col);
      if (value !== null) cells[columnName(col)] = value;
      else if (table.isUncalculated(row, col) && uncalculated.length < 20) uncalculated.push(nameOf({ sheet: table.name, row, col }));
    }
    if (!Object.keys(cells).length) continue;
    rows.push({ row: row + 1, ...cells });
    length += JSON.stringify(cells).length;
  }
  return {
    sheets: tables.map(({ name, rows, cols }) => ({ name, rows, columns: cols })),
    sheet: table.name,
    rows,
    nextRow: row < table.rows ? row + 1 : null,
    ...(uncalculated.length && { formulasWithoutResult: uncalculated }),
  };
}

function setCells(cells: { cell: string; value: string | number }[]): [Edit, () => object] {
  const changed: object[] = [];
  const edit: Edit = (workbook) => {
    for (const { cell, value } of cells) {
      const at = parseCell(workbook, cell);
      const sheet = workbook.getSheetByName(at.sheet);
      const refuse = (message: string) => new OfficeError("invalid_request", `${cell} was not changed, nor was anything else: ${message}`);
      if (sheet.getFormulaAt(at.row, at.col) !== undefined) throw refuse("it has a formula. Change the cells that the formula uses.");
      if (typeof value === "string" && value.startsWith("=")) throw refuse("formulas can't be written.");
      const before = readValue(sheet, at.row, at.col);
      if (typeof value === "string" && (typeof before === "number" || isAmount(at))) throw refuse("it needs a number, without quotation marks.");
      if (typeof value === "number" && isLimit(at) && value < 0) throw refuse("it needs a number that is zero or more.");
      if (isType(at) && !ACCOUNT_TYPES.some((type) => type === value)) throw refuse(`the type is one of ${ACCOUNT_TYPES.join(", ")}.`);
      setContent(at.sheet, at.row, at.col, value)(workbook);
      changed.push({ cell: nameOf(at), before, after: value });
    }
  };
  return [edit, () => ({ changed })];
}

const isLedger = ({ sheet, row }: CellRef) => (sheet === "Actuals" || sheet === "Budget") && row > 0;
const isAmount = (cell: CellRef) => isLimit(cell) || (isLedger(cell) && cell.col > 2);
const isType = (cell: CellRef) => isLedger(cell) && cell.col === 2;
const isLimit = ({ sheet, row, col }: CellRef) => job.inputs.some((input) => input.kind !== "text" && input.sheet === sheet && input.row === row && input.col === col);

function parseCell(workbook: Workbook, cell: string): CellRef {
  const [, sheet = "", column = "", row = ""] = /^'?([^'!]+)'?!([A-Z]{1,3})([1-9]\d{0,6})$/i.exec(cell) ?? [];
  if (!sheetNamed(workbook, sheet)) throw new OfficeError("invalid_request", `"${cell}" isn't a cell in this workbook. Write it like Variance!I3.`);
  return { sheet, row: Number(row) - 1, col: columnIndex(column) };
}
