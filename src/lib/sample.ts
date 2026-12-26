import type { XlsxCellStyleInput } from "@extend-ai/react-xlsx";
import { type Edit, write } from "./workbook.ts";

export const SAMPLE_COMPANY = "Sample company (fictional)";
export const SAMPLE_FILE = "Sample sales.xlsx";

const AMOUNT: XlsxCellStyleInput = { numberFormat: { formatString: "#,##0" } };
const PERCENT: XlsxCellStyleInput = { numberFormat: { formatString: "0.0%" } };
const HEADING: XlsxCellStyleInput = { font: { bold: true }, fill: { fillType: "solid", color: { colorType: "rgb", hex: "F0F0F0" } } };
const BOLD: XlsxCellStyleInput = { font: { bold: true } };

/** A small workbook for people who want to see how it works before they use their own. */
export const createSample: Edit = (workbook) => {
  const name = "Sales";
  workbook.addSheet(name);
  for (const other of workbook.sheetNames) if (other !== name) workbook.removeSheet(workbook.sheetNames.indexOf(other));
  const sheet = workbook.getSheetByName(name);
  [["Company", SAMPLE_COMPANY], ["Period", "January to March 2026"], ["Currency", "USD"]].forEach((row, index) => row.forEach((text, col) => write(sheet, index, col, text)));
  ["Product", "Jan", "Feb", "Mar", "Quarter"].forEach((text, col) => write(sheet, 4, col, text, col ? { ...HEADING, alignment: { horizontal: "right" } } : HEADING));
  [["Coffee", 42_000, 44_500, 47_200], ["Tea", 18_300, 17_900, 19_100], ["Pastries", 12_600, 13_400, 15_800]].forEach(([product, ...months], index) => {
    const row = 5 + index;
    write(sheet, row, 0, product!);
    months.forEach((amount, month) => write(sheet, row, month + 1, amount, AMOUNT));
    write(sheet, row, 4, `=SUM(B${row + 1}:D${row + 1})`, AMOUNT);
  });
  write(sheet, 8, 0, "Total sales", BOLD);
  ["B", "C", "D", "E"].forEach((letter, index) => write(sheet, 8, index + 1, `=SUM(${letter}6:${letter}8)`, { ...AMOUNT, ...BOLD }));
  const rest: [string, string | number, XlsxCellStyleInput][] = [["Costs", 141_300, AMOUNT], ["Net profit", "=E9-B11", AMOUNT], ["Net margin", "=B12/E9", PERCENT]];
  rest.forEach(([label, content, style], index) => {
    write(sheet, 10 + index, 0, label);
    write(sheet, 10 + index, 1, content, style);
  });
  [18, 28, 12, 12, 12].forEach((width, col) => sheet.setColumnWidth(col, width));
};
