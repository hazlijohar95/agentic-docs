import { z } from "zod";
import { addressOfCells, type Cells, keyOf, labelOf, parseCells, quoteSheet, readNamedFigures, sameKey } from "../lib/named-figures.ts";
import { type Axis, LIMIT, type Structure } from "../lib/structure.ts";
import { address, type CellChange, type CellContent, compareWorkbooks, type Engine, readValue, sheetNamed, type Workbook, type Worksheet } from "../lib/workbook.ts";
import { isKey } from "../office/figures.ts";
import { setName } from "../office/names.ts";
import { changeStructure, StructureError } from "../office/structure.ts";
import type { Job } from "./job.ts";
import { refuseName, refuseStructure } from "./publish.ts";

const MOST_CELLS = 20_000;

const block = z.string().describe("One cell or a block, with its sheet: Sales!B4 or 'Q1 sales'!A1:D9");
const lines = z.string().describe("Whole rows or whole columns of one sheet: Sales!5:7 or Sales!C:C");

/** One change to a workbook as plain data. People, the assistant, agents and the API all send these. */
export const Operation = z.discriminatedUnion("do", [
  z
    .object({
      do: z.literal("write"),
      at: z.string().describe("The top left cell, with its sheet: Sales!B4"),
      rows: z.array(z.array(z.union([z.string(), z.number(), z.null()])).min(1)).min(1),
    })
    .describe("Writes a block of cells and keeps their format. Text that starts with = is a formula, in English and with commas. An apostrophe in front keeps text as it is. Null empties a cell."),
  z
    .object({ do: z.literal("format"), cells: block, number_format: z.string().min(1).optional().describe("An Excel number format, such as #,##0.00 or 0.0% or yyyy-mm-dd"), bold: z.boolean().optional() })
    .describe("Changes how cells look, not what they hold."),
  z
    .object({ do: z.literal("insert"), lines, like: z.enum(["before", "after"]).optional().describe("Which neighbour the new ones look like. The one before if left out.") })
    .describe("Adds empty rows or columns, which then have these places. Sales!5:7 adds three rows above the old row 5. Everything that points at cells follows them."),
  z.object({ do: z.literal("delete"), lines }).describe("Deletes rows or columns with what is in them."),
  z
    .object({ do: z.literal("name_figure"), name: z.string().describe("What it is, as it should read in a memo, such as Gross margin"), cells: block.nullable() })
    .describe("Names cells so that memos and slides can show them and stay linked. One cell becomes text with its number format, several become a table whose first row is the heading. Null removes the name."),
  z.object({ do: z.literal("add_sheet"), name: z.string() }).describe("Adds an empty sheet at the end."),
  z.object({ do: z.literal("run_command"), command: z.string() }).describe("Runs a command of the workbook's own job, by its id."),
]);
export type Operation = z.infer<typeof Operation>;

/** Why an operation can't be done. Written for whoever asked for it. */
export class OperationError extends Error {}
const refuse = (message: string) => new OperationError(message);

interface Options {
  job: Job | null;
  /** A program can't see what it is about to overwrite, so it is held to more rules than a person. */
  by: "person" | "program";
}

/** Whether an operation goes through the engine, which doesn't keep everything a file can have. The others change the file itself. */
export const isResaved = (operation: Operation) => !["insert", "delete", "name_figure"].includes(operation.do);

/** Does all operations in order, or none of them, and returns the new file. */
export function runOperations(engine: Engine, bytes: Uint8Array, operations: Operation[], options: Options): Uint8Array {
  let file = bytes;
  let waiting: { edit: ContentEdit; step: number }[] = [];
  const attempt = <T>(step: number, work: () => T): T => {
    try {
      return work();
    } catch (error) {
      if (!(error instanceof OperationError) && !(error instanceof StructureError)) throw error;
      throw refuse(operations.length > 1 ? `Step ${step + 1} of ${operations.length} can't be done, so nothing was changed. ${error.message}` : error.message);
    }
  };
  let naming: { key: string; cells: Cells; step: number }[] = [];
  // Opening and saving takes most of the time in a large workbook, so operations of one sort that follow each other share it.
  const finish = () => {
    if (naming.length) {
      const names = naming;
      naming = [];
      withWorkbook(engine, file, (workbook) => {
        workbook.calculate();
        for (const { key, cells, step } of names) {
          attempt(step, () => {
            const reason = refuseName(workbook, key, cells);
            if (reason) throw refuse(reason);
          });
        }
      });
      file = names.reduce((file, { key, cells }) => setName(file, key, cells), file);
    }
    if (!waiting.length) return;
    const edits = waiting;
    waiting = [];
    file = withWorkbook(engine, file, (workbook) => {
      const written = edits.map(({ edit, step }) => ({ step, formulas: attempt(step, () => edit(workbook)) }));
      workbook.calculate();
      for (const { step, formulas } of written) attempt(step, () => formulas.forEach((cell) => checkFormula(workbook, cell)));
      return workbook.saveXlsxBytes();
    });
  };
  operations.forEach((operation, step) => {
    if (isResaved(operation)) {
      if (naming.length) finish();
      return void waiting.push({ edit: (workbook) => editContent(workbook, operation, options), step });
    }
    if (waiting.length) finish();
    if (operation.do === "name_figure" && operation.cells !== null) {
      const { name, cells } = operation;
      return void naming.push({ ...attempt(step, () => ({ key: figureKey(name), cells: blockOf(cells) })), step });
    }
    finish();
    file = attempt(step, () => changeFile(engine, file, operation, options));
  });
  finish();
  return file;
}

export interface Preview {
  /** Each operation in words. */
  steps: string[];
  /** Every cell that will show something else, at its new place, or be gone. */
  changes: CellChange[];
}

export function previewOperations(engine: Engine, bytes: Uint8Array, operations: Operation[], options: Options): Preview {
  const after = runOperations(engine, bytes, operations, options);
  return { steps: operations.map((operation) => describeOperation(operation, options.job)), changes: compareWorkbooks(engine, bytes, after, structuresOf(operations)) };
}

function withWorkbook<T>(engine: Engine, bytes: Uint8Array, use: (workbook: Workbook) => T): T {
  const workbook = engine.Workbook.fromBytes(bytes);
  try {
    return use(workbook);
  } finally {
    workbook.free();
  }
}

function figureKey(name: string): string {
  const key = isKey(name) ? name : keyOf(name);
  if (!key) throw refuse(`"${name}" can't be the name of a figure. Use letters or digits.`);
  return key;
}

// ---- What changes the file itself ----

function changeFile(engine: Engine, file: Uint8Array, operation: Operation, { job }: Options): Uint8Array {
  if (operation.do === "name_figure") {
    const key = figureKey(operation.name);
    if (!withWorkbook(engine, file, (workbook) => readNamedFigures(workbook).some((figure) => sameKey(figure.key, key)))) throw refuse(`This workbook has no figure called ${labelOf(key)}.`);
    return setName(file, key, null);
  }
  const [change] = structuresOf([operation]);
  if (!change) return file;
  const reason = refuseStructure(job, change);
  if (reason) throw refuse(reason);
  return changeStructure(engine, file, change);
}

// ---- What the engine writes ----

interface Place {
  sheet: string;
  row: number;
  col: number;
}

/** Changes the workbook and returns the cells that got a formula. */
type ContentEdit = (workbook: Workbook) => Place[];

function editContent(workbook: Workbook, operation: Operation, { job, by }: Options): Place[] {
  switch (operation.do) {
    case "write":
      return writeBlock(workbook, operation.at, operation.rows, by === "program" ? job : undefined);
    case "format": {
      const { cells, number_format: formatString, bold } = operation;
      if (formatString === undefined && bold === undefined) throw refuse("Say which format to change: number_format or bold.");
      const { sheet, places } = placesIn(workbook, blockOf(cells));
      for (const { row, col } of places) sheet.setCellStyleAt(row, col, { ...(formatString !== undefined && { numberFormat: { formatString } }), ...(bold !== undefined && { font: { bold } }) });
      return [];
    }
    case "add_sheet":
      try {
        workbook.addSheet(operation.name);
      } catch (error) {
        throw refuse(`${error instanceof Error ? error.message : "The sheet can't be added"}.`);
      }
      return [];
    case "run_command": {
      const command = job?.commands.find(({ id }) => id === operation.command);
      if (!command) throw refuse(job ? `There is no command "${operation.command}". This workbook has: ${job.commands.map(({ id }) => id).join(", ")}.` : "This workbook has no commands, because it doesn't belong to a job.");
      const reason = command.blocked(workbook);
      if (reason) throw refuse(reason);
      command.edit(workbook);
      return [];
    }
    default:
      return [];
  }
}

const TableHeadings = z.array(z.object({ displayName: z.string(), reference: z.string(), headerRowCount: z.number() }));

/** `job` is null for a program in a workbook without one, and undefined for a person. */
function writeBlock(workbook: Workbook, at: string, rows: (string | number | null)[][], job: Job | null | undefined): Place[] {
  const { sheet: name, start } = blockOf(at);
  const end = { row: start.row + rows.length - 1, col: start.col + Math.max(...rows.map((row) => row.length)) - 1 };
  const { sheet } = placesIn(workbook, { sheet: name, start, end });
  const tables = TableHeadings.catch([]).parse(sheet.tables).flatMap(({ displayName, reference, headerRowCount }) => {
    const area = headerRowCount ? parseCells(`T!${reference}`) : null;
    return area ? [{ displayName, area }] : [];
  });
  const formulas: Place[] = [];
  rows.forEach((contents, down) =>
    contents.forEach((content, across) => {
      const [row, col] = [start.row + down, start.col + across];
      const cell = `${name}!${address(row, col)}`;
      if (sheet.isSpillTarget(row, col)) throw refuse(`${cell} is filled by a formula in another cell. Change that formula.`);
      if (sheet.isMergedSecondary(row, col)) {
        if (content === null) return;
        throw refuse(`${cell} is hidden inside a merged cell. Write to the first cell of it.`);
      }
      const heading = tables.find(({ area }) => area.start.row === row && area.start.col <= col && col <= area.end.col);
      // Excel calls a file damaged when a heading differs from the name of its column.
      if (heading && content !== readValue(sheet, row, col)) throw refuse(`${cell} is a heading of the table ${heading.displayName}. Rename it in Excel, because formulas can use its name.`);
      const isFormula = typeof content === "string" && content.startsWith("=");
      if (job !== undefined) {
        const own = job?.refuseContent({ sheet: name, row, col }, content, readValue(sheet, row, col));
        const hasFormula = sheet.getFormulaAt(row, col) !== undefined;
        const isOwn = !!job?.fixed.some((item) => item.sheet === name);
        if (hasFormula && (isOwn || (!isFormula && content !== null))) throw refuse(`${cell} has a formula. Change the cells that the formula uses${isOwn ? "" : ", or write another formula"}.`);
        if (isFormula && isOwn) throw refuse(`${cell} belongs to ${job?.title}, and formulas can't be written there.`);
        if (own) throw refuse(`${cell} ${own}`);
      }
      if (isFormula) {
        sheet.setFormula(address(row, col), content);
        formulas.push({ sheet: name, row, col });
      } else sheet.setCell(address(row, col), typeof content === "string" ? content.replace(/^'/, "") : content);
    }),
  );
  return formulas;
}

/** The engine takes any text as a formula, and Excel calls a file with a broken one damaged. */
function checkFormula(workbook: Workbook, { sheet: name, row, col }: Place): void {
  const sheet = workbook.getSheetByName(name);
  const [formula, value] = [sheet.getFormulaAt(row, col) ?? "", readValue(sheet, row, col)];
  const isOpen = formula.replace(/"[^"]*"/g, "").includes('"');
  if (value === "#NAME?" || isOpen) throw refuse(`${name}!${address(row, col)} would get ${formula}, which isn't a formula this workbook can calculate.`);
  if (value === "#REF!") throw refuse(`${name}!${address(row, col)} would get ${formula}, which refers to cells that don't exist.`);
}

function placesIn(workbook: Workbook, { sheet: name, start, end }: Cells): { sheet: Worksheet; places: { row: number; col: number }[] } {
  const sheet = sheetNamed(workbook, name);
  if (!sheet) throw refuse(`There is no sheet called ${name}. This workbook has: ${workbook.sheetNames.join(", ")}.`);
  if (sheet.protection) throw refuse(`${name} is protected. Remove the protection in Excel first.`);
  const [height, width] = [end.row - start.row + 1, end.col - start.col + 1];
  if (end.row >= LIMIT.row || end.col >= LIMIT.col) throw refuse("A sheet ends at XFD1048576.");
  if (height * width > MOST_CELLS) throw refuse(`One step can change up to ${MOST_CELLS.toLocaleString("en-US")} cells.`);
  return { sheet, places: Array.from({ length: height * width }, (_, index) => ({ row: start.row + Math.floor(index / width), col: start.col + (index % width) })) };
}

function blockOf(text: string): Cells {
  const cells = parseCells(text);
  if (!cells) throw refuse(`"${text}" isn't a block of cells. Write it like Sales!B4 or 'Q1 sales'!A1:D9.`);
  return cells;
}

// ---- Rows and columns ----

const letters = (col: number) => address(0, col).slice(0, -1);
export function toOperation({ sheet, axis, kind, at, count, like }: Structure): Operation {
  const last = at + count - 1;
  const lines = `${quoteSheet(sheet)}!${axis === "row" ? `${at + 1}:${last + 1}` : `${letters(at)}:${letters(last)}`}`;
  return kind === "delete" ? { do: kind, lines } : { do: kind, lines, like: like === at ? "after" : "before" };
}

/** The rows and columns that operations add and delete, in order. */
export const structuresOf = (operations: Operation[]): Structure[] =>
  operations.flatMap((operation) => {
    if (operation.do !== "insert" && operation.do !== "delete") return [];
    const { sheet, axis, first, last } = parseLines(operation.lines);
    const like = operation.do === "insert" ? (operation.like === "after" || first === 0 ? first : first - 1) : undefined;
    return [{ sheet, axis, kind: operation.do, at: first, count: last - first + 1, ...(like !== undefined && { like }) }];
  });

function parseLines(text: string): { sheet: string; axis: Axis; first: number; last: number } {
  const [, name = "", from = "", to = ""] = /^(.+)!\$?([A-Z]{1,3}|[1-9]\d{0,6}):\$?([A-Z]{1,3}|[1-9]\d{0,6})$/i.exec(text.trim()) ?? [];
  const axis = /^\d/.test(from) ? "row" : "col";
  // A cell on both ends gives the sheet and the places in the same way as any other block.
  const cells = /^\d/.test(from) === /^\d/.test(to) ? parseCells(axis === "row" ? `${name}!A${from}:A${to}` : `${name}!${from}1:${to}1`) : null;
  if (!cells || cells.end[axis] >= LIMIT[axis]) throw refuse(`"${text}" isn't whole rows or columns. Write it like Sales!5:7 or Sales!C:C.`);
  return { sheet: cells.sheet, axis, first: cells.start[axis], last: cells.end[axis] };
}

// ---- In words ----

function describeOperation(operation: Operation, job: Job | null): string {
  switch (operation.do) {
    case "write": {
      const { sheet, start } = blockOf(operation.at);
      const width = Math.max(...operation.rows.map((row) => row.length));
      const cells = addressOfCells({ sheet, start, end: { row: start.row + operation.rows.length - 1, col: start.col + width - 1 } });
      const only: CellContent | undefined = operation.rows.length === 1 && width === 1 ? operation.rows[0]?.[0] : undefined;
      return only === null ? `Empty ${cells}` : typeof only === "string" && only.startsWith("=") ? `Write ${only} in ${cells}` : `Write to ${cells}`;
    }
    case "format": {
      const { cells, number_format: format, bold } = operation;
      return `Format ${cells} as ${[format, bold === undefined ? undefined : bold ? "bold" : "not bold"].filter(Boolean).join(" and ")}`;
    }
    case "insert":
    case "delete": {
      const { sheet, axis, first, last } = parseLines(operation.lines);
      const [one, from, to] = axis === "row" ? ["row", first + 1, last + 1] : ["column", letters(first), letters(last)];
      return `${operation.do === "insert" ? "Insert" : "Delete"} ${first === last ? `${one} ${from}` : `${one}s ${from} to ${to}`} on ${sheet}`;
    }
    case "name_figure":
      return operation.cells === null ? `Remove the figure ${operation.name}` : `Name ${operation.cells} as the figure ${operation.name}`;
    case "add_sheet":
      return `Add the sheet ${operation.name}`;
    case "run_command":
      return job?.commands.find(({ id }) => id === operation.command)?.title ?? operation.command;
  }
}

/** Reads operations that came as JSON. */
export function parseOperations(value: unknown): Operation[] {
  const parsed = z.array(Operation).min(1).max(200).safeParse(value);
  if (parsed.success) return parsed.data;
  const [issue] = parsed.error.issues;
  throw refuse(`The operations aren't valid${issue ? ` at ${issue.path.join(".") || "the top"}: ${issue.message}` : ""}.`);
}

