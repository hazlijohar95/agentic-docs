import type { XlsxCellStyleInput } from "@extend-ai/react-xlsx";
import { initWasm } from "@extend-ai/react-xlsx/vanilla";
import { type Axis, movePlace, reverse, type Structure } from "./structure.ts";

export type Engine = Awaited<ReturnType<typeof initWasm>>;
export type Workbook = InstanceType<Engine["Workbook"]>;
export type Worksheet = ReturnType<Workbook["getSheet"]>;
export type CellContent = string | number | null;

/**
 * A change to a workbook as a plain function. It runs on a copy to preview the result, on the open workbook to apply
 * it, and in Node without a browser.
 */
export type Edit = (workbook: Workbook) => void;

export interface CellChange {
  sheet: string;
  row: number;
  col: number;
  before: CellContent;
  after: CellContent;
  /** The new value as the sheet will show it. */
  shown: string;
  /** The cell goes with its row or column. Its place is then the one it had before. */
  removed?: true;
}

const letters = (col: number): string => (col < 26 ? "" : letters(Math.floor(col / 26) - 1)) + String.fromCharCode(65 + (col % 26));
export const address = (row: number, col: number) => `${letters(col)}${row + 1}`;

export function sheetNamed(workbook: Workbook, name: string): Worksheet | null {
  return workbook.sheetNames.includes(name) ? workbook.getSheetByName(name) : null;
}

/** Reads what a cell shows: the result of a formula, not its text. */
export function readValue(sheet: Worksheet, row: number, col: number): CellContent {
  const cell = sheet.getCalculatedValueAt(row, col);
  try {
    if (cell.is_empty) return null;
    const content = cell.asNumber() ?? cell.asText() ?? cell.toString();
    return content === "" ? null : content;
  } finally {
    cell.free();
  }
}

export const readNumber = (sheet: Worksheet, row: number, col: number): number => {
  const value = readValue(sheet, row, col);
  return typeof value === "number" ? value : 0;
};

export const readText = (sheet: Worksheet, row: number, col: number): string => String(readValue(sheet, row, col) ?? "");

/** Writes a value, or a formula when the text starts with "=". Only for content our own code wrote. */
export function write(sheet: Worksheet, row: number, col: number, content: string | number, style?: XlsxCellStyleInput): void {
  if (style) sheet.setCellStyleAt(row, col, style);
  if (typeof content === "string" && content.startsWith("=")) sheet.setFormula(address(row, col), content);
  else sheet.setCell(address(row, col), content);
}

/** Writes content that came from a person or a file. Text is stored as it is, so "=A1" stays text. */
export function enter(sheet: Worksheet, row: number, col: number, content: string | number, style: XlsxCellStyleInput): void {
  sheet.setCellStyleAt(row, col, style);
  sheet.setCell(address(row, col), content);
}

/** Empties every cell and removes its format. Formulas elsewhere keep pointing here, which they wouldn't if the sheet was replaced. */
export function clear(sheet: Worksheet): void {
  const [rows, cols] = extent(sheet);
  for (let row = 0; row < rows; row += 1) {
    for (let col = 0; col < cols; col += 1) {
      sheet.setCell(address(row, col), null);
      sheet.setCellStyleAt(row, col, {});
    }
  }
}

/** Replaces what a cell holds and keeps its format. Text is stored as typed, so "=A1" from a person stays text. */
export const setContent = (sheet: string, row: number, col: number, content: string | number): Edit => (workbook) =>
  workbook.getSheetByName(sheet).setCell(address(row, col), content);

/** Runs an edit on workbook bytes and returns the new bytes. */
export function applyEdit(engine: Engine, bytes: Uint8Array, edit: Edit): Uint8Array {
  const workbook = engine.Workbook.fromBytes(bytes);
  try {
    edit(workbook);
    workbook.calculate();
    return workbook.saveXlsxBytes();
  } finally {
    workbook.free();
  }
}

/** Lists every cell that shows something else afterwards or is gone. Cells that only moved along with `moves` aren't listed. */
export function compareWorkbooks(engine: Engine, old: Uint8Array, next: Uint8Array, moves: Structure[] = []): CellChange[] {
  const before = engine.Workbook.fromBytes(old);
  const after = engine.Workbook.fromBytes(next);
  try {
    before.calculate();
    after.calculate();
    return after.sheetNames.flatMap((name) => compareSheets(name, sheetNamed(before, name), after.getSheetByName(name), moves.filter(({ sheet }) => sheet === name)));
  } finally {
    before.free();
    after.free();
  }
}

function compareSheets(sheet: string, before: Worksheet | null, after: Worksheet, moves: Structure[]): CellChange[] {
  const changes = before ? removedCells(sheet, before, moves) : [];
  const [rowsBefore, colsBefore] = extent(before);
  const [rowsAfter, colsAfter] = extent(after);
  const added = (axis: Axis) => moves.reduce((sum, move) => sum + (move.axis === axis && move.kind === "insert" ? move.count : 0), 0);
  const origins = (axis: Axis, length: number) => Array.from({ length }, (_, place) => originOf(moves, axis, place));
  const rows = origins("row", Math.max(rowsBefore + added("row"), rowsAfter));
  const cols = origins("col", Math.max(colsBefore + added("col"), colsAfter));
  rows.forEach((oldRow, row) =>
    cols.forEach((oldCol, col) => {
      const old = before && oldRow !== null && oldCol !== null ? readValue(before, oldRow, oldCol) : null;
      const next = readValue(after, row, col);
      if (old !== next) changes.push({ sheet, row, col, before: old, after: next, shown: after.getFormattedValueAt(row, col) });
    }),
  );
  return changes;
}

/** The cells with content that go with their row or column. */
function removedCells(sheet: string, before: Worksheet, moves: Structure[]): CellChange[] {
  if (!moves.some(({ kind }) => kind === "delete")) return [];
  const [rows, cols] = extent(before);
  const isGone = (axis: Axis, length: number) =>
    Array.from({ length }, (_, place) => moves.reduce<number | null>((at, move) => (at === null || move.axis !== axis ? at : movePlace(move, at)), place) === null);
  const [goneRows, goneCols] = [isGone("row", rows), isGone("col", cols)];
  return goneRows.flatMap((isRowGone, row) =>
    goneCols.flatMap((isColGone, col): CellChange[] => {
      const value = isRowGone || isColGone ? readValue(before, row, col) : null;
      return value === null ? [] : [{ sheet, row, col, before: value, after: null, shown: "", removed: true }];
    }),
  );
}

/** Where a row or column was before the moves, or null when it is new. */
const originOf = (moves: Structure[], axis: Axis, place: number): number | null =>
  moves.reduceRight<number | null>((at, move) => (at === null || move.axis !== axis ? at : movePlace(reverse(move), at)), place);

export interface Difference {
  sheet: string;
  row: number;
  col: number;
  saved: CellContent;
  here: CellContent;
}

/**
 * Lists formulas that give another result here than the one stored in the file, because the engine can still differ
 * from Excel without giving an error.
 */
export function findDifferences(workbook: Workbook): Difference[] {
  const formulas = readFormulas(workbook);
  workbook.calculate();
  return formulas
    .map(({ sheet, row, col, saved }) => ({ sheet, row, col, saved, here: readValue(workbook.getSheetByName(sheet), row, col) }))
    .filter(({ saved, here }) => differs(saved, here))
    .sort((a, b) => workbook.sheetNames.indexOf(a.sheet) - workbook.sheetNames.indexOf(b.sheet) || a.row - b.row || a.col - b.col);
}

export interface Formula {
  sheet: string;
  row: number;
  col: number;
  formula: string;
  /** Its result: the one stored in the file until the workbook is calculated. */
  saved: CellContent;
}

export const readFormulas = (workbook: Workbook): Formula[] =>
  workbook.sheetNames.flatMap((sheet) => {
    const worksheet = workbook.getSheetByName(sheet);
    return formulaCells(worksheet).map((cell) => ({ sheet, ...cell, saved: readValue(worksheet, cell.row, cell.col) }));
  });

function differs(saved: CellContent, here: CellContent): boolean {
  // Some programs save formulas without results. Then only an error is suspicious.
  if (saved === null) return typeof here === "string" && here.startsWith("#");
  if (typeof saved === "number" && typeof here === "number") return Math.abs(saved - here) > 1e-9 * Math.max(1, Math.abs(saved));
  return saved !== here;
}

function formulaCells(sheet: Worksheet): { row: number; col: number; formula: string }[] {
  const cells: unknown = sheet.formulaCells;
  return Array.isArray(cells) ? cells.map(({ row, col, formula }) => ({ row: Number(row), col: Number(col), formula: String(formula) })) : [];
}

/** Rows and columns up to the last used cell. */
export function extent(sheet: Worksheet | null): [rows: number, cols: number] {
  // The engine returns [first row, first column, last row, last column], or null for an empty sheet.
  const range: unknown = sheet?.usedRange();
  if (!Array.isArray(range)) return [0, 0];
  const [, , lastRow, lastCol] = range.map(Number);
  return [(lastRow ?? -1) + 1, (lastCol ?? -1) + 1];
}
