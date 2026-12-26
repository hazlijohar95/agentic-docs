import { type Figures, isKey, type Rows } from "../office/figures.ts";
import { address, readValue, sheetNamed, type Workbook, type Worksheet } from "./workbook.ts";

/** A block of cells on one sheet, from 0 and with the last row and column included. */
export interface Cells {
  sheet: string;
  start: { row: number; col: number };
  end: { row: number; col: number };
}

/**
 * Cells that someone named as a figure. The name is an ordinary Excel name that starts with `fig_`, so it stays in the
 * file, shows in Excel's Name Manager, and follows its cells when rows are added there.
 */
export interface NamedFigure {
  key: string;
  label: string;
  /** Null when the name doesn't stand for cells on one sheet. */
  cells: Cells | null;
  /** Null when it can't be used. `problem` then says why. */
  content: string | Rows | null;
  problem: string | null;
}

const MOST_ROWS = 500;
const MOST_COLUMNS = 20;
const LONGEST_NAME = 36;
/** Excel keeps 15 digits of a number. Without a number format the engine can show more. */
const DIGITS = 15;

/** The key for a name someone typed: "Gross margin %" becomes `fig_Gross_margin`. Null when nothing usable is left. */
export function keyOf(label: string): string | null {
  const words = label.normalize("NFC").replace(/[^\p{L}\p{N}]+/gu, "_").replace(/^_+/, "");
  const key = `fig_${[...words].slice(0, LONGEST_NAME).join("").replace(/_+$/, "")}`;
  return isKey(key) ? key : null;
}

export const labelOf = (key: string) => key.slice(4).replaceAll("_", " ").trim();

/** Excel doesn't tell upper and lower case apart in names. */
export const sameKey = (a: string, b: string) => a.toLowerCase() === b.toLowerCase();

export const addressOfCells = ({ sheet, start, end }: Cells) =>
  `${sheet}!${address(start.row, start.col)}${start.row === end.row && start.col === end.col ? "" : `:${address(end.row, end.col)}`}`;

/** A sheet name as it is written in front of cells. */
export const quoteSheet = (name: string) => (/^[\p{L}_][\p{L}\p{N}_]*$/u.test(name) ? name : `'${name.replaceAll("'", "''")}'`);

/** The cells as a formula would refer to them. `parseCells` reads it back. */
export const referenceTo = (cells: Cells) => `${quoteSheet(cells.sheet)}!${addressOfCells(cells).slice(cells.sheet.length + 1)}`;

/** Reads `Sales!B4` or `'Q1 sales'!$A$1:$D$9`. */
export function parseCells(text: string): Cells | null {
  const [, quoted, plain, fromCol, fromRow, toCol = fromCol, toRow = fromRow] =
    /^=?(?:'((?:[^']|'')+)'|([^'!,:()]+))!\$?([A-Z]{1,3})\$?([1-9]\d{0,6})(?::\$?([A-Z]{1,3})\$?([1-9]\d{0,6}))?$/i.exec(text.trim()) ?? [];
  const sheet = quoted?.replaceAll("''", "'") ?? plain;
  if (!sheet || !fromCol || !fromRow || !toCol || !toRow) return null;
  const [rows, cols] = [[Number(fromRow) - 1, Number(toRow) - 1], [columnOf(fromCol), columnOf(toCol)]];
  return { sheet, start: { row: Math.min(...rows), col: Math.min(...cols) }, end: { row: Math.max(...rows), col: Math.max(...cols) } };
}

const columnOf = (letters: string) => [...letters.toUpperCase()].reduce((index, letter) => index * 26 + letter.charCodeAt(0) - 64, 0) - 1;

/** What the cells show, with their number formats: text for one cell, rows for several. */
export function readCells(workbook: Workbook, cells: Cells): Pick<NamedFigure, "content" | "problem"> {
  const { start, end } = cells;
  const refuse = (problem: string) => ({ content: null, problem });
  const sheet = sheetNamed(workbook, cells.sheet);
  if (!sheet) return refuse(`There is no sheet called ${cells.sheet}.`);
  const [height, width] = [end.row - start.row + 1, end.col - start.col + 1];
  if (height > MOST_ROWS || width > MOST_COLUMNS) return refuse(`A figure can have up to ${MOST_ROWS} rows and ${MOST_COLUMNS} columns.`);
  const rows: string[][] = [];
  for (let row = start.row; row <= end.row; row += 1) {
    const shown: string[] = [];
    for (let col = start.col; col <= end.col; col += 1) {
      if (isError(sheet, row, col)) return refuse(`${cells.sheet}!${address(row, col)} has the error ${readValue(sheet, row, col)}.`);
      shown.push(readShown(sheet, row, col));
    }
    rows.push(shown);
  }
  if (!rows.flat().some(Boolean)) return refuse(`${addressOfCells(cells)} is empty.`);
  return { content: height === 1 && width === 1 ? rows[0]![0]! : rows, problem: null };
}

function isError(sheet: Worksheet, row: number, col: number): boolean {
  const cell = sheet.getCalculatedValueAt(row, col);
  try {
    return cell.is_error;
  } finally {
    cell.free();
  }
}

function readShown(sheet: Worksheet, row: number, col: number): string {
  const shown = sheet.getFormattedValueAt(row, col).trim();
  return /^-?\d+\.\d+$/.test(shown) && shown.replace(/\D/g, "").length > DIGITS ? String(Number(Number(shown).toPrecision(DIGITS))) : shown;
}

/** Every figure people named in a workbook that is calculated, in the order of the sheets. */
export function readNamedFigures(workbook: Workbook): NamedFigure[] {
  const names: unknown = workbook.namedRanges;
  if (!Array.isArray(names)) return [];
  const position = ({ cells }: NamedFigure) => (cells ? workbook.sheetNames.indexOf(cells.sheet) : -1);
  return names
    .map(({ name, scope, refersTo }) => ({ key: String(name), scope: String(scope), refersTo: String(refersTo) }))
    .filter(({ key, scope }) => scope === "workbook" && isKey(key))
    .map(({ key, refersTo }): NamedFigure => {
      const cells = parseCells(refersTo);
      return { key, label: labelOf(key), cells, ...(cells ? readCells(workbook, cells) : { content: null, problem: `It refers to ${refersTo}, which isn't one block of cells.` }) };
    })
    .sort((a, b) => position(a) - position(b) || (a.cells?.start.row ?? 0) - (b.cells?.start.row ?? 0) || (a.cells?.start.col ?? 0) - (b.cells?.start.col ?? 0));
}

export const usableFigures = (named: NamedFigure[]): Figures =>
  Object.fromEntries(named.flatMap(({ key, label, content }) => (content === null ? [] : [[key, { label, content }]])));

/** Names to offer for cells, the best first: the text beside them, that with the heading above, and the sheet. */
export function suggestLabel(workbook: Workbook, { sheet: name, start, end }: Cells, taken: string[]): string {
  const sheet = sheetNamed(workbook, name);
  if (!sheet) return "";
  const nearest = (cells: [row: number, col: number][]) => cells.map(([row, col]) => readValue(sheet, row, col)).find((value) => typeof value === "string" && /\p{L}/u.test(value)) ?? "";
  const above = nearest(Array.from({ length: Math.min(start.row, 50) }, (_, index) => [start.row - 1 - index, start.col]));
  const isOne = start.row === end.row && start.col === end.col;
  const beside = isOne ? nearest(Array.from({ length: Math.min(start.col, 50) }, (_, index) => [start.row, start.col - 1 - index])) : "";
  const free = [beside, `${beside} ${above}`, above, name].filter((label) => {
    const key = keyOf(String(label));
    return key && !taken.some((other) => sameKey(other, key));
  });
  const key = keyOf(String(free[0] ?? ""));
  return key ? labelOf(key) : "";
}
