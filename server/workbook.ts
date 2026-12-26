import { initWasm } from "@extend-ai/react-xlsx/vanilla";
import { strFromU8, unzipSync } from "fflate";
import { budgetVsActual } from "../src/jobs/budget-vs-actual.ts";
import { ACCOUNT_TYPES, type AccountType, type ComparisonJob, type Inputs, type Ledger, type Line } from "../src/jobs/comparison.ts";
import type { Comparison } from "../src/jobs/job.ts";
import { type Operation, OperationError, runOperations, structuresOf } from "../src/jobs/operations.ts";
import { calculateAndCompare, nameOf, type Warning } from "../src/jobs/publish.ts";
import { yearOnYear } from "../src/jobs/year-on-year.ts";
import { readAmount } from "../src/lib/compare.ts";
import { findLoss } from "../src/lib/loss.ts";
import { addressOfCells, type NamedFigure, readNamedFigures } from "../src/lib/named-figures.ts";
import { type CellContent, compareWorkbooks, type Engine, readValue, type Workbook } from "../src/lib/workbook.ts";
import { openArchive } from "./archive.ts";
import { asset, reading } from "./office.ts";
import { OfficeError } from "./office-error.ts";
import { columnIndex, columnName, readTables, type Table } from "./table.ts";

/** What the actuals can be compared with. */
const COMPARISONS = { budget: budgetVsActual, last_year: yearOnYear };
export type Against = keyof typeof COMPARISONS;
export type SourceSheet = "Actuals" | "Budget" | "Last year";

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
  | { action: "start"; against: Against; inputs: Inputs }
  | { action: "import"; workbook: Uint8Array; sheet: SourceSheet; source: Uint8Array; from: Import }
  | { action: "write"; workbook: Uint8Array; sheet: SourceSheet; periods: string[]; lines: Line[] }
  /** Changes any Excel workbook. */
  | { action: "change"; workbook: Uint8Array; operations: Operation[] }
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
        COMPARISONS[task.against].start(task.inputs)(workbook);
        workbook.calculate();
        return { file: workbook.saveXlsxBytes(), answer: {} };
      } finally {
        workbook.free();
      }
    }
    case "import": {
      const { lines, skipped } = reading("source", () => readTables(engine, task.source, (tables) => readLines(pickTable(tables, task.from.sheet), task.from)));
      const periods = task.from.periods.map(({ name }) => name);
      return edit(engine, task.workbook, fill(task.sheet, { periods, lines }), (workbook) => ({ ...summarize(periods, lines), skipped, ...figuresOn(workbook, task.sheet) }));
    }
    case "write":
      return edit(engine, task.workbook, fill(task.sheet, task), (workbook) => ({ ...summarize(task.periods, task.lines), ...figuresOn(workbook, task.sheet) }));
    case "change":
      return reading("workbook", () => changeWorkbook(engine, task.workbook, task.operations));
    case "compare":
      return edit(engine, task.workbook, (workbook, job) => {
        const command = job.commands.find(({ id }) => id === "compare")!;
        const reason = command.blocked(workbook);
        if (reason) throw new OfficeError("no_report", reason);
        command.edit(workbook);
      });
    case "report":
      return edit(engine, task.workbook, null);
  }
}

type JobEdit = (workbook: Workbook, job: ComparisonJob) => void;

/** Opens a job's workbook, changes it, and answers with what the report says after that. */
function edit(engine: Engine, file: Uint8Array, change: JobEdit | null, describe: (workbook: Workbook) => object = () => ({})): WorkbookResult {
  return reading("workbook", () => {
    const { bytes, format } = openArchive(file, "workbook");
    if (format !== "xlsx") throw new OfficeError("wrong_file_type", "The workbook has to be an Excel file (.xlsx).");
    const workbook = engine.Workbook.fromBytes(bytes);
    try {
      const job = jobOf(workbook);
      if (!job) throw new OfficeError("unknown_job", "This workbook wasn't made here. It needs the sheets Inputs, Actuals, and Budget or Last year.");
      const warnings = calculateAndCompare(workbook);
      let saved: Uint8Array | null = null;
      if (change) {
        change(workbook, job);
        workbook.calculate();
        const result = workbook.saveXlsxBytes();
        refuseLoss(bytes, result);
        saved = result;
      }
      return { file: saved, answer: { ...describe(workbook), ...describeReport(workbook, job, warnings) } };
    } finally {
      workbook.free();
    }
  });
}

const MOST_CHANGES = 200;

function changeWorkbook(engine: Engine, file: Uint8Array, operations: Operation[]): WorkbookResult {
  const { bytes, format } = openArchive(file, "workbook");
  if (format !== "xlsx") throw new OfficeError("wrong_file_type", "The workbook has to be an Excel file (.xlsx or .xlsm).");
  const { job, warnings } = withWorkbook(engine, bytes, (workbook) => ({ job: jobOf(workbook), warnings: calculateAndCompare(workbook) }));
  let changed: Uint8Array;
  try {
    changed = runOperations(engine, bytes, operations, { job, by: "program" });
  } catch (error) {
    throw error instanceof OperationError ? new OfficeError("invalid_request", error.message) : error;
  }
  refuseLoss(bytes, changed);
  const cells = compareWorkbooks(engine, bytes, changed, structuresOf(operations));
  // Read again from the new file, so that the answer is what the file really has.
  return withWorkbook(engine, changed, (workbook) => {
    workbook.calculate();
    const figures = readNamedFigures(workbook).map(describeFigure);
    return {
      file: changed,
      answer: {
        changed: cells.slice(0, MOST_CHANGES).map((change) => ({ cell: nameOf(change), before: change.before, after: change.after, ...(change.removed && { removed: true }) })),
        ...(cells.length > MOST_CHANGES && { notListed: cells.length - MOST_CHANGES }),
        figures,
        ...(job ? describeReport(workbook, job, warnings) : { warnings }),
      },
    };
  });
}

function refuseLoss(before: Uint8Array, after: Uint8Array): void {
  const lost = findLoss(before, () => after);
  // Excel refuses a file that says it can have macros in its name and not inside, or the other way round.
  if (isMacroEnabled(before) && !isMacroEnabled(after) && !lost.includes("macros")) lost.push("macro format (.xlsm)");
  if (lost.length) throw new OfficeError("invalid_request", `Saving this workbook here would lose its ${lost.join(", ")}, so it was left alone. Make the change in Excel.`);
}

const isMacroEnabled = (file: Uint8Array) => /macroEnabled/i.test(strFromU8(unzipSync(file, { filter: ({ name }) => name === "[Content_Types].xml" })["[Content_Types].xml"] ?? new Uint8Array()));

const jobOf = (workbook: Workbook) => Object.values(COMPARISONS).find((job) => job.recognizes(workbook)) ?? null;

function withWorkbook<T>(engine: Engine, bytes: Uint8Array, use: (workbook: Workbook) => T): T {
  const workbook = engine.Workbook.fromBytes(bytes);
  try {
    return use(workbook);
  } finally {
    workbook.free();
  }
}

const describeFigure = ({ label, cells, content, problem }: NamedFigure) => ({
  name: label,
  cells: cells && addressOfCells(cells),
  ...(problem ? { problem } : Array.isArray(content) ? { rows: content.length, firstRows: content.slice(0, 3) } : { value: content }),
});

/** An import replaces a whole sheet, and the names on it stay where they were, perhaps on another account. */
function figuresOn(workbook: Workbook, sheet: string): object {
  const figures = readNamedFigures(workbook).filter(({ cells }) => cells?.sheet === sheet);
  return figures.length ? { figuresToCheck: figures.map(describeFigure) } : {};
}

const cents = (amount: number) => Math.round(amount * 100) / 100;

function describeReport(workbook: Workbook, job: ComparisonJob, warnings: Warning[]): object {
  const inputs = Object.fromEntries(job.inputs.map((input) => [input.label, { cell: nameOf(input), value: readValue(workbook.getSheetByName(input.sheet), input.row, input.col) }]));
  const checks = job.checks(workbook).filter(({ passed }) => !passed).map(({ title, detail, cell }) => ({ title, detail, cell: cell && nameOf(cell) }));
  const report = job.problem(workbook) ? null : job.report(workbook);
  const amounts = ({ label, actual, base, variance }: Comparison) => ({ label, actual: cents(actual), [job.basis.words.than]: cents(base), variance: cents(variance) });
  return {
    inputs,
    report: report && {
      totals: report.totals.map(amounts),
      accounts: report.lines.length,
      marked: report.lines.filter(({ flagged }) => flagged).map((line) => ({ ...amounts(line), comment: line.comment, commentCell: nameOf(line.commentCell) })),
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

function fill(sheet: SourceSheet, { periods, lines }: Ledger): JobEdit {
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
  return (workbook, job) => {
    if (!isSource(job, sheet)) throw refuse(`This workbook has no ${sheet} sheet. It compares Actuals with ${job.basis.name}.`);
    job.fill(sheet, { periods, lines })(workbook);
  };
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

const isSource = (job: ComparisonJob, sheet: string) => sheet === "Actuals" || sheet === job.basis.name;
