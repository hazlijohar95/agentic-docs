import { address, type CellContent, type Engine, extent, readValue, type Worksheet } from "../src/lib/workbook.ts";
import { openArchive } from "./archive.ts";
import { OfficeError } from "./office-error.ts";

/** One sheet of a spreadsheet someone else made, as it was saved. */
export interface Table {
  name: string;
  rows: number;
  cols: number;
  /** Text and numbers as stored. A date is the text the sheet shows. */
  read: (row: number, col: number) => CellContent;
  /** Whether the cell has a formula whose result isn't in the file, so that `read` can't know it. */
  isUncalculated: (row: number, col: number) => boolean;
}

/** Opens an Excel or CSV file for reading. Nothing is recalculated, so the numbers are those the other program saved. */
export function readTables<T>(engine: Engine, bytes: Uint8Array, use: (tables: Table[]) => T): T {
  const isZip = bytes[0] === 0x50 && bytes[1] === 0x4b;
  const isOldExcel = bytes[0] === 0xd0 && bytes[1] === 0xcf;
  if (!isZip && !isOldExcel) return use([readCsv(bytes)]);
  if (isZip && openArchive(bytes, "file").format !== "xlsx") throw new OfficeError("wrong_file_type", "The file has to be an Excel or CSV file.");
  const workbook = engine.Workbook.fromBytes(bytes);
  try {
    return use(workbook.sheetNames.map((name) => readSheet(name, workbook.getSheetByName(name))));
  } finally {
    workbook.free();
  }
}

function readSheet(name: string, sheet: Worksheet): Table {
  const [rows, cols] = extent(sheet);
  return {
    name,
    rows,
    cols,
    read: (row, col) => {
      const value = readValue(sheet, row, col);
      return typeof value === "number" && isDate(sheet, row, col) ? sheet.getFormattedValueAt(row, col) : value;
    },
    isUncalculated: (row, col) => readValue(sheet, row, col) === null && sheet.getFormulaAt(row, col) !== undefined,
  };
}

function isDate(sheet: Worksheet, row: number, col: number): boolean {
  const style: { numberFormat?: { isDateFormat?: boolean } } | null | undefined = sheet.getCellStyleAt(row, col);
  return style?.numberFormat?.isDateFormat === true;
}

/** Keeps every field as text, because reading 0400 as a number would lose the zero. */
function readCsv(bytes: Uint8Array): Table {
  const text = decode(bytes);
  if (text.includes("\0") || /^\s*</.test(text)) throw new OfficeError("wrong_file_type", "The file has to be an Excel or CSV file.");
  const [firstLine = ""] = text.split(/\r?\n/, 1);
  const separator = [",", ";", "\t"].reduce((best, next) => (firstLine.split(next).length > firstLine.split(best).length ? next : best));
  const rows = splitCsv(text, separator);
  return {
    name: "CSV",
    rows: rows.length,
    cols: rows.reduce((most, row) => Math.max(most, row.length), 0),
    read: (row, col) => rows[row]?.[col]?.trim() || null,
    isUncalculated: () => false,
  };
}

function decode(bytes: Uint8Array): string {
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder("utf-16le").decode(bytes);
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(bytes);
  } catch {
    // Excel on Windows saves plain CSV like this.
    return new TextDecoder("windows-1252").decode(bytes);
  }
}

function splitCsv(text: string, separator: string): string[][] {
  const rows: string[][] = [];
  let [row, field, quoted]: [string[], string, boolean] = [[], "", false];
  const endRow = () => {
    rows.push([...row, field]);
    [row, field] = [[], ""];
  };
  for (let index = 0; index < text.length; index += 1) {
    const character = text[index]!;
    if (quoted) {
      if (character !== '"') field += character;
      else if (text[index + 1] === '"') {
        field += '"';
        index += 1;
      } else quoted = false;
    } else if (character === '"' && !field) quoted = true;
    else if (character === separator) {
      row.push(field);
      field = "";
    } else if (character === "\n") endRow();
    else if (character !== "\r") field += character;
  }
  if (quoted) throw new OfficeError("unreadable_file", "The CSV file has a quotation mark that is never closed.");
  if (field || row.length) endRow();
  return rows;
}

/** Turns column letters such as "AB" into a number that starts at 0. */
export function columnIndex(letters: string): number {
  if (!/^[A-Z]{1,3}$/i.test(letters)) throw new OfficeError("invalid_request", `"${letters}" isn't a column. Use letters, such as D.`);
  return [...letters.toUpperCase()].reduce((index, letter) => index * 26 + letter.charCodeAt(0) - 64, 0) - 1;
}

export const columnName = (col: number) => address(0, col).slice(0, -1);
