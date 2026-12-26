import type { Check, Job } from "../jobs/job.ts";
import { type Cells, type NamedFigure, parseCells, quoteSheet, referenceTo } from "../lib/named-figures.ts";
import { address, type CellChange, type CellContent, extent, readValue, sheetNamed, type Workbook } from "../lib/workbook.ts";

const MOST_CELLS = 2000;
const MOST_CHANGES = 100;

interface State {
  job: Job | null;
  selection: Cells | null;
  figures: NamedFigure[];
  failedChecks: Check[];
}

/** The workbook in a few lines, for a model that can read the cells it needs itself. */
export function describeWorkbook(workbook: Workbook, { job, selection, figures, failedChecks }: State): string {
  const sheets = workbook.sheetNames.map((name) => {
    const [rows, cols] = extent(sheetNamed(workbook, name));
    return `- ${quoteSheet(name)}: ${rows && cols ? `A1:${address(rows - 1, cols - 1)}` : "empty"}`;
  });
  return [
    "Sheets:",
    ...sheets,
    selection && `Selected: ${referenceTo(selection)}`,
    figures.length && ["Figures:", ...figures.map(({ label, cells, problem }) => `- ${label}${cells ? ` is ${referenceTo(cells)}` : ""}${problem ? ` and can't be used. ${problem}` : ""}`)].join("\n"),
    job && [`Job: ${job.title}. Commands for run_command:`, ...job.commands.map(({ id, title, blocked }) => `- ${id}: ${title}${blocked(workbook) ? `. Not now: ${blocked(workbook)}` : ""}`)].join("\n"),
    failedChecks.length && ["Checks that need attention:", ...failedChecks.map(({ title, detail }) => `- ${title}: ${detail}`)].join("\n"),
  ]
    .filter(Boolean)
    .join("\n");
}

/** One line for each row, such as `B4 =SUM(B2:B3) is 150`. */
export function readForModel(workbook: Workbook, text: string): string {
  const cells = parseCells(text);
  if (!cells) throw new Error(`"${text}" isn't a block of cells. Write it like Sales!A1:F40 or 'Q1 sales'!B4.`);
  const { sheet: name, start, end } = cells;
  const sheet = sheetNamed(workbook, name);
  if (!sheet) throw new Error(`There is no sheet called ${name}. This workbook has: ${workbook.sheetNames.join(", ")}.`);
  const [rows, cols] = extent(sheet);
  const [last, right] = [Math.min(end.row, rows - 1), Math.min(end.col, cols - 1)];
  const size = Math.max(0, last - start.row + 1) * Math.max(0, right - start.col + 1);
  if (size > MOST_CELLS) throw new Error(`That is ${size.toLocaleString("en-US")} cells. Read up to ${MOST_CELLS.toLocaleString("en-US")} at a time.`);
  const lines: string[] = [];
  for (let row = start.row; row <= last; row += 1) {
    const filled: string[] = [];
    for (let col = start.col; col <= right; col += 1) {
      const value = readValue(sheet, row, col);
      const formula = sheet.getFormulaAt(row, col);
      if (value === null && formula === undefined) continue;
      const shown = sheet.getFormattedValueAt(row, col).trim();
      filled.push(`${address(row, col)} ${formula === undefined ? "" : `${formula} is `}${written(value)}${typeof value === "number" && shown && shown !== String(value) ? ` shown as ${shown}` : ""}`);
    }
    if (filled.length) lines.push(filled.join("; "));
  }
  return lines.join("\n") || "These cells are empty.";
}

/** Quotation marks tell text that looks like a number from a number. */
const written = (value: CellContent) => (value === null ? "empty" : JSON.stringify(value));

export function describeChanges(changes: CellChange[]): string {
  if (!changes.length) return "Applied. No cell shows something else.";
  const lines = changes.slice(0, MOST_CHANGES).map(({ sheet, row, col, before, after, removed }) => `${sheet}!${address(row, col)}: ${written(before)} ${removed ? "was deleted with its row or column" : `became ${written(after)}`}`);
  return ["Applied. These cells changed:", ...lines, ...(changes.length > MOST_CHANGES ? [`and ${changes.length - MOST_CHANGES} more`] : [])].join("\n");
}
