import type { XlsxCellStyleInput } from "@extend-ai/react-xlsx";
import { address, clear, type Edit, enter, extent, readNumber, readText, readValue, sheetNamed, type Workbook, type Worksheet, write } from "../lib/workbook.ts";
import { slug } from "../office/figures.ts";
import type { BasisWords, Check, Command, Comparison, Job, Problem } from "./job.ts";
import { publishComparison } from "./comparison-publication.ts";

const INPUTS = "Inputs";
const ACTUALS = "Actuals";
const VARIANCE = "Variance";

/** The kinds of accounts, in the order of the report. The last two come below operating profit, such as interest and tax. */
export const ACCOUNT_TYPES = ["Revenue", "Cost", "Other income", "Other cost"] as const;
export type AccountType = (typeof ACCOUNT_TYPES)[number];
const isIncome = (type: string) => type === "Revenue" || type === "Other income";
const isOther = (type: string) => type.startsWith("Other ");
/** An account with an amount for each period. An empty amount counts as zero. */
export type Line = [code: string, account: string, type: AccountType, ...amounts: (number | null)[]];

export interface Ledger {
  periods: string[];
  lines: Line[];
}

/** What the actuals are compared with, and how to say it. */
export interface Basis {
  /** The sheet and its column in the report. */
  name: string;
  words: BasisWords;
  over: string;
  under: string;
  /** Finishes a comment about an account that has an amount only in the actuals. */
  unmatched: string;
  /** The check for accounts that are only in the actuals. */
  matching: { title: string; detail: string };
  periods: { title: string; match: (actual: string, base: string) => boolean };
}

export interface ComparisonJob extends Job {
  basis: Basis;
  /** Sets up the workbook without any accounts. */
  start: (inputs: Inputs) => Edit;
  /** Replaces everything on a source sheet. A comparison that was already made is made again, because its formulas end at the last account. */
  fill: (sheet: string, ledger: Ledger) => Edit;
}

const solid = (hex: string): XlsxCellStyleInput["fill"] => ({ fillType: "solid", color: { colorType: "rgb", hex } });
const HEADING: XlsxCellStyleInput = { font: { bold: true }, fill: solid("F0F0F0") };
const AMOUNT_HEADING: XlsxCellStyleInput = { ...HEADING, alignment: { horizontal: "right" } };
// For formulas that return text. The grid draws cells without a number format smaller, and "@" would turn an edited formula into text.
const TEXT_RESULT: XlsxCellStyleInput = { numberFormat: { formatString: ";;;@" } };
const TEXT: XlsxCellStyleInput = { numberFormat: { formatString: "@" } };
const MONEY: XlsxCellStyleInput = { numberFormat: { formatString: "#,##0;(#,##0);-" } };
const PERCENT: XlsxCellStyleInput = { numberFormat: { formatString: "0.0%;(0.0%);-" } };
// Blue marks cells people are meant to change, as finance models usually do.
const INPUT: XlsxCellStyleInput = { font: { color: { colorType: "rgb", hex: "1F4FBF" } } };
const bold = (style: XlsxCellStyleInput): XlsxCellStyleInput => ({ ...style, font: { ...style.font, bold: true } });

const FIRST_INPUT_ROW = 2;
const inputRow = { company: 2, period: 3, currency: 4, amount: 5, percent: 6 };
const AMOUNT_CELL = `${INPUTS}!$B$${inputRow.amount + 1}`;
const PERCENT_CELL = `${INPUTS}!$B$${inputRow.percent + 1}`;

export interface Inputs {
  company: string;
  period: string;
  currency: string;
  /** A variance is marked when it reaches this amount and this share of what it is compared with, such as 0.05. */
  amount: number;
  share: number;
}

const shareLabel = (basis: Basis) => `and at least this share of ${basis.words.than}`;

const start = (basis: Basis, { company, period, currency, amount, share }: Inputs): Edit => (workbook) => {
  const names = [INPUTS, ACTUALS, basis.name];
  for (const name of names) workbook.addSheet(name);
  for (const name of workbook.sheetNames) {
    if (!names.includes(name)) workbook.removeSheet(workbook.sheetNames.indexOf(name));
  }

  const inputs = workbook.getSheetByName(INPUTS);
  write(inputs, 0, 0, "Inputs", bold({ font: { size: 14 } }));
  const rows: [string, string | number, XlsxCellStyleInput][] = [
    ["Company", company, { ...INPUT, ...TEXT }],
    ["Period", period, { ...INPUT, ...TEXT }],
    ["Currency", currency, { ...INPUT, ...TEXT }],
    ["Mark a variance of at least", amount, { ...INPUT, ...MONEY }],
    [shareLabel(basis), share, { ...INPUT, ...PERCENT }],
  ];
  rows.forEach(([label, value, style], index) => {
    write(inputs, FIRST_INPUT_ROW + index, 0, label, TEXT);
    enter(inputs, FIRST_INPUT_ROW + index, 1, value, style);
  });
  setWidths(inputs, [34, 30]);
  for (const name of [ACTUALS, basis.name]) writeLedger(workbook.getSheetByName(name), { periods: [], lines: [] });
};

function writeLedger(sheet: Worksheet, { periods, lines }: Ledger): void {
  clear(sheet);
  ["Code", "Account", "Type", ...periods].forEach((heading, col) => enter(sheet, 0, col, heading, col < 3 ? HEADING : { ...AMOUNT_HEADING, ...TEXT }));
  lines.forEach((line, index) => {
    line.forEach((content, col) => content !== null && enter(sheet, index + 1, col, content, col < 3 ? TEXT : MONEY));
  });
  sheet.setFreezePanes(1, 0);
  setWidths(sheet, [9, 24, 13, ...periods.map(() => 12)]);
}

const setWidths = (sheet: Worksheet, widths: number[]) => widths.forEach((width, col) => sheet.setColumnWidth(col, width));

interface Account {
  code: string;
  name: string;
  type: string;
  row: number;
}

/** Upper and lower case don't matter, as in the formulas. */
function readType(sheet: Worksheet, row: number): string {
  const type = readText(sheet, row, 2).trim();
  return ACCOUNT_TYPES.find((known) => known.toLowerCase() === type.toLowerCase()) ?? type;
}

function readAccounts(workbook: Workbook, sheetName: string): Account[] {
  const sheet = sheetNamed(workbook, sheetName);
  if (!sheet) return [];
  const [rows] = extent(sheet);
  const accounts: Account[] = [];
  for (let row = 1; row < rows; row += 1) {
    const code = readText(sheet, row, 0);
    if (code) accounts.push({ code, name: readText(sheet, row, 1), type: readType(sheet, row), row });
  }
  return accounts;
}

/** An unknown type is shown with the costs. */
const typeOrder = (type: string) => ACCOUNT_TYPES.findIndex((known) => known === type) + 1 || 2;

const COL = { type: 2, actual: 3, base: 4, variance: 5, percent: 6, status: 7, comment: 8 };

/**
 * The column after the last period. Periods run from column D to the first one without a heading or with a total, so
 * that a total or a note beside the table isn't added to the amounts.
 */
function periodsEnd(sheet: Worksheet | null): number {
  const [, cols] = extent(sheet);
  let col = 3;
  while (sheet && col < cols && !/^(total|$)/i.test(readText(sheet, 0, col).trim())) col += 1;
  return col;
}

function readPeriods(workbook: Workbook, sheetName: string): string[] {
  const sheet = sheetNamed(workbook, sheetName);
  return sheet ? Array.from({ length: periodsEnd(sheet) - 3 }, (_, index) => readText(sheet, 0, index + 3).trim()) : [];
}

/** Adds up an account over all periods. SUMIFS would be shorter, but it treats the codes 0100 and 100 as the same. */
function sumAccount(workbook: Workbook, sheetName: string, codeCell: string): string {
  const sheet = sheetNamed(workbook, sheetName);
  const last = Math.max(extent(sheet)[0], 2);
  const range = `'${sheetName}'!`;
  const lastColumn = address(0, Math.max(periodsEnd(sheet) - 1, 3)).slice(0, -1);
  return `=SUMPRODUCT((${range}$A$2:$A$${last}=${codeCell})*${range}$D$2:$${lastColumn}$${last})`;
}

function compare(workbook: Workbook, basis: Basis): void {
  const actuals = readAccounts(workbook, ACTUALS);
  const known = new Set(actuals.map(({ code }) => code));
  const accounts = [...actuals, ...readAccounts(workbook, basis.name).filter(({ code }) => !known.has(code))]
    .filter(({ code }, index, all) => all.findIndex((other) => other.code === code) === index)
    .sort((a, b) => typeOrder(a.type) - typeOrder(b.type));

  const old = sheetNamed(workbook, VARIANCE);
  const comments = new Map(old ? readVariance(old).map(({ code, comment }) => [code, comment]) : []);
  if (old) workbook.removeSheet(workbook.sheetNames.indexOf(VARIANCE));
  const sheet = workbook.getSheet(workbook.addSheet(VARIANCE));

  ["Code", "Account", "Type", "Actual", basis.name, "Variance", "Variance %", "Status", "Comment"].forEach((heading, col) => write(sheet, 0, col, heading, col >= COL.actual && col <= COL.percent ? AMOUNT_HEADING : HEADING));
  accounts.forEach(({ code, name, type }, index) => {
    const row = index + 1;
    const r = row + 1;
    [code, name, type].forEach((text, col) => write(sheet, row, col, text, TEXT));
    write(sheet, row, COL.actual, sumAccount(workbook, ACTUALS, `$A${r}`), MONEY);
    write(sheet, row, COL.base, sumAccount(workbook, basis.name, `$A${r}`), MONEY);
    write(sheet, row, COL.variance, `=IF(OR(C${r}="Revenue",C${r}="Other income"),D${r}-E${r},E${r}-D${r})`, MONEY);
    writePercent(sheet, row, PERCENT);
    write(
      sheet,
      row,
      COL.status,
      `=IF(AND(ABS(F${r})>=${AMOUNT_CELL},ABS(F${r})>=ABS(E${r})*${PERCENT_CELL}),IF(F${r}<0,"Worse","Better"),"")`,
      TEXT_RESULT,
    );
    const comment = comments.get(code);
    if (comment) write(sheet, row, COL.comment, comment, TEXT);
  });

  const last = accounts.length + 1;
  const total = accounts.length + 2;
  const sumOf = (column: string, type: string) => `SUMIFS(${column}$2:${column}$${last},$C$2:$C$${last},"${type}")`;
  const sum = (type: AccountType) => (column: string) => `=${sumOf(column, type)}`;
  // Higher costs are worse, so their variance is added to that of the profit.
  const less = (column: string) => (column === "F" ? "+" : "-");
  const totals: [string, (column: string) => string][] = [
    ["Total revenue", sum("Revenue")],
    ["Total costs", sum("Cost")],
    ["Operating profit", (column) => `=${column}${total + 1}${less(column)}${column}${total + 2}`],
  ];
  if (accounts.some(({ type }) => isOther(type))) {
    totals.push(["Other income", sum("Other income")], ["Other costs", sum("Other cost")]);
    totals.push(["Net profit", (column) => `=${column}${total + 3}+${column}${total + 4}${less(column)}${column}${total + 5}`]);
  }
  totals.forEach(([label, formula], index) => {
    const row = total + index;
    write(sheet, row, 1, label, bold({}));
    write(sheet, row, COL.actual, formula("D"), bold(MONEY));
    write(sheet, row, COL.base, formula("E"), bold(MONEY));
    write(sheet, row, COL.variance, formula("F"), bold(MONEY));
    writePercent(sheet, row, bold(PERCENT));
  });
  sheet.setFreezePanes(1, 2);
  setWidths(sheet, [9, 24, 13, 13, 13, 13, 11, 10, 62]);
}

const writePercent = (sheet: Worksheet, row: number, style: XlsxCellStyleInput) =>
  write(sheet, row, COL.percent, `=IF(E${row + 1}=0,"",F${row + 1}/ABS(E${row + 1}))`, style);

interface VarianceLine extends Comparison {
  code: string;
  type: string;
  status: string;
  comment: string;
  row: number;
}

const readFigure = (sheet: Worksheet, row: number): Comparison => ({
  label: readText(sheet, row, 1),
  actual: readNumber(sheet, row, COL.actual),
  base: readNumber(sheet, row, COL.base),
  variance: readNumber(sheet, row, COL.variance),
});

function readVariance(sheet: Worksheet): VarianceLine[] {
  const [rows] = extent(sheet);
  const lines: VarianceLine[] = [];
  for (let row = 1; row < rows; row += 1) {
    const code = readText(sheet, row, 0);
    if (!code) continue;
    const [type, status, comment] = [COL.type, COL.status, COL.comment].map((col) => readText(sheet, row, col)) as [string, string, string];
    lines.push({ ...readFigure(sheet, row), code, type, status, comment, row });
  }
  return lines;
}

function readTotals(sheet: Worksheet): Comparison[] {
  const [rows] = extent(sheet);
  const totals: Comparison[] = [];
  for (let row = 1; row < rows; row += 1) if (!readText(sheet, row, 0) && readText(sheet, row, 1)) totals.push(readFigure(sheet, row));
  return totals;
}

/** Reading a cell without a number gives 0, which would look like a real amount in a memo. */
function problem(workbook: Workbook): Problem | null {
  const sheet = sheetNamed(workbook, VARIANCE);
  const [rows] = extent(sheet);
  const totals = new Set<string>();
  for (let row = 1; sheet && row < rows; row += 1) {
    const [code, label] = [readText(sheet, row, 0), readText(sheet, row, 1)];
    if (!code && !label) continue;
    for (const col of [COL.actual, COL.base, COL.variance]) {
      const value = readValue(sheet, row, col);
      if (typeof value === "number") continue;
      const message = `${VARIANCE}!${address(row, col)} should hold an amount for ${label || code}, but it ${value === null ? "is empty" : `says ${value}`}.`;
      return { message, cell: { sheet: VARIANCE, row, col } };
    }
    const status = readText(sheet, row, COL.status);
    if (status.startsWith("#")) return { message: `${VARIANCE}!${address(row, COL.status)} says ${status}.`, cell: { sheet: VARIANCE, row, col: COL.status } };
    if (code) continue;
    // Documents find a total by its name, so with two alike one would show the amount of the other.
    if (totals.has(slug(label))) return { message: `The total "${label}" has nearly the same name as another one. Rename it, using the letters A to Z.`, cell: { sheet: VARIANCE, row, col: 1 } };
    totals.add(slug(label));
  }
  return null;
}

function draftComments(workbook: Workbook, basis: Basis): void {
  const sheet = workbook.getSheetByName(VARIANCE);
  const currency = readText(workbook.getSheetByName(INPUTS), inputRow.currency, 1);
  for (const line of readVariance(sheet)) {
    if (line.status && !line.comment) write(sheet, line.row, COL.comment, describeVariance(workbook, basis, line, currency), TEXT);
  }
}

/** States only what the figures show. The cause isn't in the workbook, so the comment leaves it open. */
function describeVariance(workbook: Workbook, basis: Basis, line: VarianceLine, currency: string): string {
  const gap = Math.abs(line.actual - line.base);
  const amount = `${currency} ${Math.round(gap).toLocaleString("en-US")}`;
  if (line.base === 0) return `${amount} ${basis.unmatched}. Reason: `;
  const direction = line.actual > line.base ? basis.over : basis.under;
  const month = widestMonth(workbook, basis, line);
  return `${amount} ${direction}${month ? `, with the widest gap in ${month}` : ""}. Reason: `;
}

function widestMonth(workbook: Workbook, basis: Basis, { code, actual, base }: VarianceLine): string | null {
  const [actuals, bases] = [ACTUALS, basis.name].map((name) => workbook.getSheetByName(name)) as [Worksheet, Worksheet];
  const rowOf = (name: string) => readAccounts(workbook, name).find((account) => account.code === code)?.row;
  const [actualRow, baseRow] = [rowOf(ACTUALS), rowOf(basis.name)];
  if (!actualRow || !baseRow) return null;
  const sign = Math.sign(actual - base);
  let widest: { month: string; gap: number } | null = null;
  for (let col = 3; col < periodsEnd(actuals); col += 1) {
    const month = readText(actuals, 0, col);
    if (!basis.periods.match(month, readText(bases, 0, col))) return null;
    const gap = sign * (readNumber(actuals, actualRow, col) - readNumber(bases, baseRow, col));
    if (!widest || gap > widest.gap) widest = { month, gap };
  }
  return widest && widest.gap > 0 ? widest.month : null;
}

const missingSheet = (workbook: Workbook, basis: Basis) => [INPUTS, ACTUALS, basis.name].find((name) => !workbook.sheetNames.includes(name));
const notCompared = (basis: Basis) => `Compare the actuals with ${basis.words.the} first.`;
const isCompared = (workbook: Workbook) => workbook.sheetNames.includes(VARIANCE);

function needsComments(workbook: Workbook): boolean {
  const sheet = sheetNamed(workbook, VARIANCE);
  return !!sheet && readVariance(sheet).some(({ status, comment }) => status && !comment);
}

const commandsFor = (basis: Basis): Command[] => [
  {
    id: "compare",
    title: `Compare actuals with ${basis.words.than}`,
    detail: "Builds the Variance sheet with formulas and marks the variances above your limits. Comments you wrote are kept.",
    words: ["variance", "budget", "actual", "bva", "last year", "yoy", "growth", "difference", "build", "fp&a"],
    sheet: VARIANCE,
    suggest: (workbook) => !isCompared(workbook),
    blocked: (workbook) => {
      const missing = missingSheet(workbook, basis);
      if (missing) return `The ${missing} sheet is missing.`;
      const empty = [ACTUALS, basis.name].find((name) => !readAccounts(workbook, name).length);
      return empty ? `The ${empty} sheet has no accounts yet.` : null;
    },
    edit: (workbook) => compare(workbook, basis),
  },
  {
    id: "comments",
    title: "Draft comments for the marked variances",
    detail: "Writes what the figures show and leaves the reason for you, because the workbook doesn't contain it.",
    words: ["explain", "comment", "commentary", "why", "narrative", "write"],
    sheet: VARIANCE,
    suggest: needsComments,
    blocked: (workbook) => {
      if (!isCompared(workbook)) return notCompared(basis);
      return needsComments(workbook) ? null : "Every marked variance already has a comment.";
    },
    edit: (workbook) => draftComments(workbook, basis),
  },
];

function checks(workbook: Workbook, basis: Basis): Check[] {
  const actuals = readAccounts(workbook, ACTUALS);
  const bases = readAccounts(workbook, basis.name);
  const unmatched = actuals.find(({ code }) => !bases.some((base) => base.code === code));
  const untyped = [ACTUALS, basis.name].flatMap((sheet) =>
    (sheet === ACTUALS ? actuals : bases).filter(({ type }) => !ACCOUNT_TYPES.some((known) => known === type)).map((account) => ({ ...account, sheet })),
  )[0];
  const repeats = [ACTUALS, basis.name].flatMap((sheet) => {
    const accounts = sheet === ACTUALS ? actuals : bases;
    const repeat = accounts.find(({ code }, index) => accounts.findIndex((other) => other.code === code) !== index);
    return repeat ? [{ ...repeat, sheet }] : [];
  });
  const [periods, basePeriods] = [ACTUALS, basis.name].map((name) => readPeriods(workbook, name)) as [string[], string[]];
  const samePeriods = periods.length === basePeriods.length && periods.every((period, index) => basis.periods.match(period, basePeriods[index]!));
  const results: Check[] = [
    {
      title: basis.matching.title,
      passed: !unmatched,
      detail: unmatched ? `${unmatched.name} (${unmatched.code}) ${basis.matching.detail}` : `${actuals.length} accounts matched.`,
      cell: unmatched && { sheet: ACTUALS, row: unmatched.row, col: 1 },
    },
    {
      title: "No account appears twice",
      passed: !repeats.length,
      detail: repeats[0] ? `${repeats[0].code} is repeated on ${repeats[0].sheet}.` : "All codes are unique.",
      cell: repeats[0] && { sheet: repeats[0].sheet, row: repeats[0].row, col: 0 },
    },
    {
      title: "Every account has a type",
      passed: !untyped,
      detail: untyped ? `${untyped.name} is ${untyped.type ? `"${untyped.type}"` : "empty"} on ${untyped.sheet}, so no total includes it. Use ${ACCOUNT_TYPES.join(", ")}.` : "The totals include every account.",
      cell: untyped && { sheet: untyped.sheet, row: untyped.row, col: 2 },
    },
    {
      // Every period is added up, so a budget for the year would be compared with the actuals of a quarter.
      title: basis.periods.title,
      passed: samePeriods,
      detail: samePeriods ? "The headings match." : `Actuals has ${periods.join(", ") || "no periods"}. ${basis.name} has ${basePeriods.join(", ") || "no periods"}.`,
      cell: samePeriods ? undefined : { sheet: basis.name, row: 0, col: 3 },
    },
  ];

  const sheet = sheetNamed(workbook, VARIANCE);
  if (!sheet) return [...results, { title: `Actuals are compared with ${basis.words.the}`, passed: false, detail: notCompared(basis) }];

  const lines = readVariance(sheet);
  const uncovered = [...actuals, ...bases].find(({ code }) => !lines.some((line) => line.code === code));
  const profit = readTotals(sheet).at(-1);
  const expected = profitOf(workbook, ACTUALS) - profitOf(workbook, basis.name);
  const tied = !uncovered && !!profit && Math.abs(profit.variance - expected) < 0.005;
  const uncommented = lines.find(({ status, comment }) => status && !comment);
  const unexplained = lines.find(({ status, comment }) => status && comment.trimEnd().endsWith("Reason:"));
  const open = uncommented ?? unexplained;
  const unreadable = problem(workbook);
  return [
    ...results,
    { title: "The report can be read", passed: !unreadable, detail: unreadable?.message ?? "Every amount in it is a number.", cell: unreadable?.cell },
    {
      title: "The profit variance agrees with the source sheets",
      passed: tied,
      detail: uncovered
        ? `${uncovered.name} is missing from the Variance sheet. Compare again.`
        : tied
          ? `Recalculated separately from Actuals and ${basis.name}.`
          : `The sheet shows ${Math.round(profit?.variance ?? 0).toLocaleString("en-US")}, the sources give ${Math.round(expected).toLocaleString("en-US")}.`,
    },
    {
      title: "Every marked variance is explained",
      passed: !open,
      detail: open ? `${open.label} still needs ${uncommented ? "a comment" : "a reason"}.` : "All marked variances have a reason.",
      cell: open && { sheet: VARIANCE, row: open.row, col: COL.comment },
    },
  ];
}

function profitOf(workbook: Workbook, sheetName: string): number {
  const sheet = workbook.getSheetByName(sheetName);
  const end = periodsEnd(sheet);
  let profit = 0;
  for (const { row, type } of readAccounts(workbook, sheetName)) {
    for (let col = 3; col < end; col += 1) profit += (isIncome(type) ? 1 : -1) * readNumber(sheet, row, col);
  }
  return profit;
}

interface Definition extends Pick<Job, "id" | "title" | "detail" | "fileName"> {
  basis: Basis;
  sample: { inputs: Inputs; actuals: Ledger; base: Ledger };
}

/** Compares actuals with something else, account by account. What that is decides only the names, the words and which periods belong together. */
export function comparisonJob({ basis, sample, ...about }: Definition): ComparisonJob {
  return {
    ...about,
    basis,
    firstSheet: ACTUALS,
    start: (inputs) => start(basis, inputs),
    fill: (sheet, ledger) => (workbook) => {
      writeLedger(workbook.getSheetByName(sheet), ledger);
      if (isCompared(workbook)) compare(workbook, basis);
    },
    create: (workbook) => {
      start(basis, sample.inputs)(workbook);
      writeLedger(workbook.getSheetByName(ACTUALS), sample.actuals);
      writeLedger(workbook.getSheetByName(basis.name), sample.base);
    },
    recognizes: (workbook) => !missingSheet(workbook, basis),
    commands: commandsFor(basis),
    rebuilt: [VARIANCE],
    fixed: [
      { sheet: INPUTS, rows: inputRow.percent + 1, cols: 2 },
      { sheet: ACTUALS, rows: 1, cols: 3 },
      { sheet: basis.name, rows: 1, cols: 3 },
      { sheet: VARIANCE, rows: 1, cols: COL.comment + 1 },
    ],
    inputs: [
      { label: "Company", kind: "text", sheet: INPUTS, row: inputRow.company, col: 1 },
      { label: "Period", kind: "text", sheet: INPUTS, row: inputRow.period, col: 1 },
      { label: "Currency", kind: "text", sheet: INPUTS, row: inputRow.currency, col: 1 },
      { label: "Mark a variance of at least", kind: "number", sheet: INPUTS, row: inputRow.amount, col: 1 },
      { label: shareLabel(basis), kind: "percent", sheet: INPUTS, row: inputRow.percent, col: 1, help: "A variance is marked only when it passes both limits." },
    ],
    refuseContent: ({ sheet, row, col }, content, before) => {
      const isLimit = sheet === INPUTS && col === 1 && (row === inputRow.amount || row === inputRow.percent);
      const isLedger = (sheet === ACTUALS || sheet === basis.name) && row > 0;
      if (isLimit && (typeof content !== "number" || content < 0)) return "needs a number that is zero or more, without quotation marks.";
      if (typeof content === "string" && ((isLedger && col > COL.type) || (typeof before === "number" && [INPUTS, ACTUALS, basis.name, VARIANCE].includes(sheet)))) return "needs a number, without quotation marks.";
      if (isLedger && col === COL.type && content !== null && !ACCOUNT_TYPES.some((type) => type === content)) return `needs one of these types: ${ACCOUNT_TYPES.join(", ")}.`;
      return null;
    },
    checks: (workbook) => checks(workbook, basis),
    problem,
    report: (workbook) => {
      const [sheet, inputs] = [sheetNamed(workbook, VARIANCE), sheetNamed(workbook, INPUTS)];
      if (!sheet || !inputs) return null;
      return {
        title: about.title,
        basis: basis.words,
        company: readText(inputs, inputRow.company, 1),
        period: readText(inputs, inputRow.period, 1),
        currency: readText(inputs, inputRow.currency, 1),
        totals: readTotals(sheet),
        lines: readVariance(sheet).map(({ row, status, ...line }) => ({
          ...line,
          flagged: !!status,
          cell: { sheet: VARIANCE, row, col: COL.variance },
          commentCell: { sheet: VARIANCE, row, col: COL.comment },
        })),
      };
    },
    publish: publishComparison,
  };
}
