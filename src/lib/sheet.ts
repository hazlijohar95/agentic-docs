import type { XlsxCellAddress, XlsxCellEdit, XlsxViewerController } from "@extend-ai/react-xlsx";
import { toExcelDate, toNumber } from "./compare.ts";
import { movePlace, type Structure } from "./structure.ts";
import type { ReviewCell, ReviewColumn, ReviewTable } from "./review.ts";

/** Where an inserted cell came from. `stored` tells whether the cell still holds what was inserted. */
export interface SourcedCell {
  documentId: string;
  column: string;
  source: ReviewCell;
  stored: string | number;
  confirmed: boolean;
}

export type SourcedCells = ReadonlyMap<string, SourcedCell>;

/** Lets sources follow their cells when rows or columns are added or taken out. */
export function moveSources(cells: SourcedCells, change: Structure): SourcedCells {
  return new Map(
    [...cells].flatMap(([key, sourced]): [string, SourcedCell][] => {
      const { sheetName, cell } = parseCellKey(key);
      if (sheetName !== change.sheet) return [[key, sourced]];
      const place = movePlace(change, cell[change.axis]);
      return place === null ? [] : [[cellKey(sheetName, { ...cell, [change.axis]: place }), sourced]];
    }),
  );
}

type Worksheet = NonNullable<ReturnType<XlsxViewerController["getActiveWorksheet"]>>;

const PIXELS_PER_CHARACTER = 7.5;
const DEFAULT_COLUMN_CHARACTERS = 8.43;
const HEADER_FILL = "F0F0F0";

export const cellKey = (sheetName: string, { row, col }: XlsxCellAddress) => `${sheetName}\n${row}:${col}`;

export function parseCellKey(key: string): { sheetName: string; cell: XlsxCellAddress } {
  const [sheetName = "", address = ""] = key.split("\n");
  const [row = 0, col = 0] = address.split(":").map(Number);
  return { sheetName, cell: { row, col } };
}

function readCell(worksheet: Worksheet, { row, col }: XlsxCellAddress): string | number | null {
  const value = worksheet.getCellAt(row, col);
  try {
    if (value.is_empty) return null;
    return value.asNumber() ?? value.asText() ?? value.toString();
  } finally {
    value.free();
  }
}

export const holdsInserted = (worksheet: Worksheet, cell: XlsxCellAddress, sourced: SourcedCell) =>
  readCell(worksheet, cell) === sourced.stored;

const includedIndexes = (table: ReviewTable) => table.columns.flatMap((column, index) => (column.included ? [index] : []));

/** Counts the filled cells that inserting the table at `origin` would replace. */
export function countOverwritten(worksheet: Worksheet, table: ReviewTable, origin: XlsxCellAddress): number {
  const width = includedIndexes(table).length;
  let count = 0;
  for (let row = 0; row <= table.rows.length; row += 1) {
    for (let col = 0; col < width; col += 1) {
      const content = readCell(worksheet, { row: origin.row + row, col: origin.col + col });
      if (content !== null && content !== "") count += 1;
    }
  }
  return count;
}

/** Writes the table with its headings as one undo step and returns the source of every cell it touched (null for blanks). */
export function insertTable(
  controller: XlsxViewerController,
  table: ReviewTable,
  origin: XlsxCellAddress,
  documentId: string,
): Map<string, SourcedCell | null> {
  const worksheet = controller.getActiveWorksheet();
  const sheet = controller.activeSheet;
  if (!worksheet || !sheet) throw new Error("Select a worksheet first.");

  const edits: XlsxCellEdit[] = [];
  const touched = new Map<string, SourcedCell | null>();
  includedIndexes(table).forEach((index, offset) => {
    const column = table.columns[index]!;
    const col = origin.col + offset;
    const heading = { row: origin.row, col };
    edits.push({ cell: heading, kind: "value", text: asText(column.name) }, { cell: heading, kind: "fill", color: HEADER_FILL });
    touched.set(cellKey(sheet.name, heading), null);

    const decimals = countDecimals(table.rows.map((row) => row[index]?.value ?? ""));
    table.rows.forEach((row, rowIndex) => {
      const cell = { row: origin.row + 1 + rowIndex, col };
      const source = row[index];
      if (!source) {
        if (readCell(worksheet, cell) !== null) edits.push({ cell, kind: "value", text: "" });
        touched.set(cellKey(sheet.name, cell), null);
        return;
      }
      const { stored, format } = toStored(column, source.value, decimals);
      edits.push({ cell, kind: "numberFormat", text: format }, { cell, kind: "value", text: typeof stored === "number" ? String(stored) : asText(stored) });
      touched.set(cellKey(sheet.name, cell), { documentId, column: column.name, source, stored, confirmed: false });
    });
  });

  controller.applyCellEdits(sheet.name, edits);
  return touched;
}

/** A leading apostrophe makes the workbook keep text as typed, so "007" keeps its zeros and "=A1" is not a formula. */
const asText = (text: string) => `'${text}`;

function toStored({ kind }: ReviewColumn, value: string, decimals: number): { stored: string | number; format: string } {
  if (kind === "number") {
    const number = toNumber(value);
    if (number !== null) return { stored: number, format: decimals ? `#,##0.${"0".repeat(decimals)}` : "#,##0" };
  }
  if (kind === "date") {
    const date = toExcelDate(value);
    if (date !== null) return { stored: date, format: "yyyy-mm-dd" };
  }
  return { stored: value, format: "@" };
}

const countDecimals = (values: string[]) => Math.max(0, ...values.map((value) => value.split(".")[1]?.length ?? 0));

/** Widens columns that are too narrow for the table. Call before inserting, so that one undo removes the table. */
export function fitColumns(controller: XlsxViewerController, table: ReviewTable, origin: XlsxCellAddress): void {
  const worksheet = controller.getActiveWorksheet();
  if (!worksheet) return;
  includedIndexes(table).forEach((index, offset) => {
    const col = origin.col + offset;
    const longest = Math.max(table.columns[index]!.name.length, ...table.rows.map((row) => (row[index]?.value.length ?? 0) + 2));
    const width = Math.min(320, longest * PIXELS_PER_CHARACTER + 16);
    if (width > (worksheet.getColumnWidth(col) ?? DEFAULT_COLUMN_CHARACTERS) * PIXELS_PER_CHARACTER) controller.resizeColumn(col, width);
  });
}

export function toA1({ row, col }: XlsxCellAddress): string {
  let letters = "";
  for (let rest = col + 1; rest > 0; rest = Math.floor((rest - 1) / 26)) letters = String.fromCharCode(65 + ((rest - 1) % 26)) + letters;
  return `${letters}${row + 1}`;
}
