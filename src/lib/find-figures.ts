import { type Cells, keyOf, labelOf, type NamedFigure, readCells, sameKey } from "./named-figures.ts";
import { extent, readValue, sheetNamed, type Workbook, type Worksheet } from "./workbook.ts";

/** What stands under the title of a memo or slides. */
export interface About {
  company: string;
  period: string;
  currency: string;
}

/** Cells worth showing in a memo, found without anyone naming them. */
export interface FoundFigure extends NamedFigure {
  cells: Cells;
  content: NonNullable<NamedFigure["content"]>;
  /** Whether it is one of the few to start with. */
  isLikely: boolean;
}

// Enough for a summary, and quick in a workbook with hundreds of thousands of cells.
const [MOST_SHEETS, MOST_ROWS, MOST_COLUMNS] = [8, 300, 30];
const [MOST_VALUES, MOST_TABLES] = [6, 2];
const [LIKELY_VALUES, LIKELY_TABLES] = [3, 1];
const [TABLE_ROWS, TABLE_COLUMNS] = [25, 8];
/** Rows at the top that can say what the workbook is about. */
const TITLE_ROWS = 12;

const RESULT = /\b(total|net|profit|loss|margin|ebitda|ebit|balance|surplus|deficit|sum|average)\b/i;
const SUMS = /^=\s*(SUM|SUBTOTAL)\(/i;
const YEAR = /^(19|20)\d\d$/;
/** Headings of a column that stands for the whole row, so that a name does without them. */
const WHOLE = /^(total|sum|quarter|year|ytd|full year|amount|value|balance)$/i;

interface Cell {
  row: number;
  col: number;
  shown: string;
  isNumber: boolean;
  formula: string | null;
}

/** The results and small tables of a calculated workbook, in the order of its sheets. */
export function findFigures(workbook: Workbook): FoundFigure[] {
  const values: (Candidate & { score: number })[] = [];
  const tables: Candidate[] = [];
  for (const name of workbook.sheetNames.slice(0, MOST_SHEETS)) {
    const sheet = sheetNamed(workbook, name);
    if (!sheet) continue;
    for (const block of blocksOf(readRows(sheet))) {
      const found = readBlock(name, block);
      values.push(...found.values);
      if (found.table) tables.push(found.table);
    }
  }
  // The strongest first, and those that come last on a sheet are usually the result of the others.
  const best = values.map((value, index) => ({ ...value, index })).sort((a, b) => b.score - a.score || b.index - a.index);
  const taken: string[] = [];
  const use = (candidates: Candidate[], most: number, likely: number) => {
    const used: FoundFigure[] = [];
    for (const { label, cells } of candidates) {
      if (used.length === most) break;
      const key = [label, `${label} ${cells.sheet}`].map(keyOf).find((key) => key && !taken.some((other) => sameKey(other, key)));
      const { content } = readCells(workbook, cells);
      if (!key || content === null) continue;
      taken.push(key);
      used.push({ key, label: labelOf(key), cells, content, problem: null, isLikely: used.length < likely });
    }
    return used;
  };
  const position = ({ cells }: FoundFigure) => [workbook.sheetNames.indexOf(cells.sheet), cells.start.row, cells.start.col] as const;
  return [...use(best, MOST_VALUES, LIKELY_VALUES), ...use(tables, MOST_TABLES, LIKELY_TABLES)].sort((a, b) => {
    const [from, to] = [position(a), position(b)];
    return from[0] - to[0] || from[1] - to[1] || from[2] - to[2];
  });
}

interface Candidate {
  label: string;
  cells: Cells;
}

function readRows(sheet: Worksheet): Cell[][] {
  const [rows, cols] = extent(sheet);
  return Array.from({ length: Math.min(rows, MOST_ROWS) }, (_, row) =>
    Array.from({ length: Math.min(cols, MOST_COLUMNS) }, (_, col): Cell | null => {
      const value = readValue(sheet, row, col);
      return value === null ? null : { row, col, shown: sheet.getFormattedValueAt(row, col).trim(), isNumber: typeof value === "number", formula: sheet.getFormulaAt(row, col) ?? null };
    }).filter((cell) => cell !== null),
  );
}

/** Rows that follow each other without an empty one between them. */
function blocksOf(rows: Cell[][]): Cell[][][] {
  const blocks: Cell[][][] = [[]];
  for (const row of rows) {
    if (row.length) blocks.at(-1)!.push(row);
    else if (blocks.at(-1)!.length) blocks.push([]);
  }
  return blocks.filter(({ length }) => length);
}

const isHeading = ({ shown, isNumber }: Cell) => !isNumber || YEAR.test(shown) || /\p{L}|\d[/-]\d/u.test(shown);

function readBlock(sheet: string, block: Cell[][]): { values: (Candidate & { score: number })[]; table: Candidate | null } {
  // Lines of text above a table belong to it as its title.
  const first = block.findIndex((row) => row.length > 1);
  if (first < 0) return { values: [], table: null };
  const rows = block.slice(first);
  const title = block[first - 1]?.[0]?.shown;
  const [top, ...body] = rows;
  const headings = body.length && top!.every(isHeading) && body.some((row) => row.some(({ isNumber }) => isNumber)) ? top! : null;

  const values = (headings ? body : rows).flatMap((row) => {
    const [label, ...rest] = row;
    if (!label || label.isNumber || !/\p{L}/u.test(label.shown)) return [];
    const numbers = rest.filter(({ isNumber }) => isNumber);
    // Of several numbers the last is usually the total. A percentage beside them says little on its own.
    const cell = numbers.findLast(({ shown }) => !shown.includes("%")) ?? numbers.at(-1);
    if (!cell) return [];
    const score = (RESULT.test(label.shown) ? 2 : 0) + (cell.formula && SUMS.test(cell.formula) ? 2 : cell.formula ? 1 : 0);
    // In a table without results every row is as good as another, so none is offered.
    if (!score && (headings || rows.length > MOST_VALUES)) return [];
    // One of several numbers isn't the whole row, so its heading has to say which.
    const heading = numbers.length > 1 ? headings?.find(({ col }) => col === cell.col)?.shown : undefined;
    const says = heading && !WHOLE.test(heading) && !label.shown.toLowerCase().includes(heading.toLowerCase()) ? `${label.shown} ${heading}` : label.shown;
    return [{ label: says, score, cells: { sheet, start: { row: cell.row, col: cell.col }, end: { row: cell.row, col: cell.col } } }];
  });

  const cols = rows.flat().map(({ col }) => col);
  const [left, right] = [Math.min(...cols), Math.max(...cols)];
  const fits = headings && headings.length > 1 && rows.length > 2 && rows.length <= TABLE_ROWS && right - left < TABLE_COLUMNS;
  return { values, table: fits ? { label: title ?? sheet, cells: { sheet, start: { row: top![0]!.row, col: left }, end: { row: rows.at(-1)![0]!.row, col: right } } } : null };
}

const COMPANY = /\b(sdn\.? bhd|bhd|berhad|ltd|limited|inc|llc|llp|plc|gmbh|ag|corp|corporation|pte|pty|b\.?v|s\.?a|s\.?r\.?l)\.?$/i;
const PERIOD = /\b(q[1-4]|fy|h[12]|quarter|year|months?|jan\w*|feb\w*|mar\w*|apr\w*|may|june?|july?|aug\w*|sep\w*|oct\w*|nov\w*|dec\w*)\b.*(19|20)\d\d\b/i;
const CURRENCY = /(?:\bin |\()([A-Z]{3})\b/;
const LONGEST = 80;

/** What the first rows say the workbook is about. Empty where they don't, because a wrong company is worse than none. */
export function findAbout(workbook: Workbook): About {
  const about: About = { company: "", period: "", currency: "" };
  const currencies = new Set(Intl.supportedValuesOf("currency"));
  const set = (part: keyof About, text: string) => {
    if (!about[part] && text.length <= LONGEST) about[part] = text;
  };
  for (const name of workbook.sheetNames.slice(0, MOST_SHEETS)) {
    const sheet = sheetNamed(workbook, name);
    if (!sheet) continue;
    for (const row of readRows(sheet).slice(0, TITLE_ROWS)) {
      const [label, value] = row;
      const part = /^(company|period|currency)( name)?:?$/i.exec(label?.shown ?? "")?.[1]?.toLowerCase();
      if (value && row.length === 2 && part) set(part as keyof About, value.shown);
      const code = row.map(({ shown }) => CURRENCY.exec(shown)?.[1]).find((code) => code && currencies.has(code));
      if (code) set("currency", code);
      // Only a line of its own is a title. In a table the same words are a heading.
      if (!label || row.length > 1 || label.isNumber) continue;
      if (COMPANY.test(label.shown)) set("company", label.shown);
      else if (PERIOD.test(label.shown)) set("period", label.shown);
    }
  }
  return about;
}

export const describeAbout = ({ company, period, currency }: About): string =>
  [company, period, currency && `Amounts in ${currency}`].map((part) => part.trim()).filter(Boolean).join(" · ");
