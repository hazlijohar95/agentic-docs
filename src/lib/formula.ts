import { type Axis, LIMIT, movePlace, moveSpan, type Structure } from "./structure.ts";
import { address } from "./workbook.ts";

/** The rows or the columns of a reference. A fixed end is one with a dollar sign. */
interface Span {
  first: number;
  last: number;
  firstFixed: boolean;
  lastFixed: boolean;
}

/** `A1`, `$A$1:B9`, and whole columns or rows such as `B:B`, whose other span is null. */
export interface Reference {
  /** As it is written, without quotation marks, or null when the formula doesn't name a sheet. */
  sheet: string | null;
  row: Span | null;
  col: Span | null;
  isBlock: boolean;
}

const NAME = String.raw`[\p{L}\p{N}_.\\?]`;
const SHEET = String.raw`(?:'(?:[^']|'')+'|(?:\[[^\]]*\])?${NAME}+(?::${NAME}+)?)!`;
const CELL = String.raw`(\$?)([A-Z]{1,3})(\$?)(\d{1,7})(?::(\$?)([A-Z]{1,3})(\$?)(\d{1,7}))?`;
const COLUMNS = String.raw`(\$?)([A-Z]{1,3}):(\$?)([A-Z]{1,3})`;
const ROWS = String.raw`(\$?)(\d{1,7}):(\$?)(\d{1,7})`;
/** Text, references, errors, column names in brackets and other names, in that order, so that only a real reference is found. */
const TOKEN = new RegExp(
  String.raw`"(?:[^"]|"")*"|(${SHEET})?(?:${CELL}|${COLUMNS}|${ROWS})(?!${NAME}|[(!\[])|#REF!(?:\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?)?|(\[(?:[^\[\]']|'.|\[(?:[^\[\]']|'.)*\])*\])|${SHEET}|${NAME}+`,
  "giu",
);

const columnOf = (letters: string) => [...letters.toUpperCase()].reduce((index, letter) => index * 26 + letter.charCodeAt(0) - 64, 0) - 1;
const lettersOf = (col: number) => address(0, col).slice(0, -1);

function span(first: number, last: number, firstFixed: boolean, lastFixed: boolean): Span {
  return first <= last ? { first, last, firstFixed, lastFixed } : { first: last, last: first, firstFixed: lastFixed, lastFixed: firstFixed };
}

const fits = (reference: Reference) => (["row", "col"] as const).every((axis) => !reference[axis] || (reference[axis].first >= 0 && reference[axis].last < LIMIT[axis]));

function write({ row, col, isBlock }: Reference): string {
  const end = (which: "first" | "last") =>
    `${col ? `${col[`${which}Fixed`] ? "$" : ""}${lettersOf(col[which])}` : ""}${row ? `${row[`${which}Fixed`] ? "$" : ""}${row[which] + 1}` : ""}`;
  return isBlock ? `${end("first")}:${end("last")}` : end("first");
}

/**
 * Changes the references in a formula. `change` returns the new reference, the one it got to leave it as it is, or null
 * for cells that are gone. References to other files and through several sheets stay. `onColumns` gets the table columns
 * a formula names, such as `[Amount]`.
 */
export function mapReferences(formula: string, change: (reference: Reference) => Reference | null, onColumns?: (brackets: string) => void): string {
  return formula.replace(TOKEN, (token: string, ...groups: (string | undefined)[]) => {
    const [prefix, colFixed, col, rowFixed, row, toColFixed, toCol, toRowFixed, toRow, firstColFixed, firstCol, lastColFixed, lastCol, firstRowFixed, firstRow, lastRowFixed, lastRow, brackets] = groups;
    if (brackets) onColumns?.(brackets);
    const sheet = prefix?.slice(0, -1).replace(/^'([^]*)'$/, "$1").replaceAll("''", "'") ?? null;
    if (sheet && /[[:]/.test(sheet)) return token;
    let reference: Reference;
    if (col && row) {
      const isBlock = !!toCol && !!toRow;
      reference = {
        sheet,
        col: span(columnOf(col), columnOf(toCol ?? col), !!colFixed, !!(isBlock ? toColFixed : colFixed)),
        row: span(Number(row) - 1, Number(toRow ?? row) - 1, !!rowFixed, !!(isBlock ? toRowFixed : rowFixed)),
        isBlock,
      };
    } else if (firstCol && lastCol) reference = { sheet, col: span(columnOf(firstCol), columnOf(lastCol), !!firstColFixed, !!lastColFixed), row: null, isBlock: true };
    else if (firstRow && lastRow) reference = { sheet, col: null, row: span(Number(firstRow) - 1, Number(lastRow) - 1, !!firstRowFixed, !!lastRowFixed), isBlock: true };
    else return token;
    if (!fits(reference)) return token;
    const changed = change(reference);
    if (changed === reference) return token;
    return changed && fits(changed) ? `${prefix ?? ""}${write(changed)}` : "#REF!";
  });
}

/** The formula a cell has when the same one was filled into it from `rows` above and `cols` to the left. */
export function fillFormula(formula: string, rows: number, cols: number): string {
  const by = (span: Span | null, distance: number) => span && shiftEnds(span, (place, fixed) => (fixed ? place : place + distance));
  return mapReferences(formula, (reference) => ({ ...reference, row: by(reference.row, rows), col: by(reference.col, cols) }));
}

const shiftEnds = ({ first, last, firstFixed, lastFixed }: Span, shift: (place: number, fixed: boolean) => number): Span =>
  span(shift(first, firstFixed), shift(last, lastFixed), firstFixed, lastFixed);

const same = (a: string | null, b: string) => a?.toLowerCase() === b.toLowerCase();

function withSpan(reference: Reference, axis: Axis, moved: [number, number] | null): Reference | null {
  const old = reference[axis];
  if (!old || !moved) return null;
  return moved[0] === old.first && moved[1] === old.last ? reference : { ...reference, [axis]: { ...old, first: moved[0], last: moved[1] } };
}

/** Lets the references of a formula on sheet `host` follow their cells. */
export const followCells = (formula: string, host: string | null, change: Structure, onColumns?: (brackets: string) => void): string =>
  mapReferences(formula, (reference) => {
    const span = reference[change.axis];
    return span && same(reference.sheet ?? host, change.sheet) ? withSpan(reference, change.axis, moveSpan(change, span.first, span.last)) : reference;
  }, onColumns);

/** The same for a name. Without dollar signs a name means another cell in each cell that uses it, so it has nothing to follow. */
export const followName = (formula: string, change: Structure): string =>
  mapReferences(formula, (reference) => {
    const span = reference[change.axis];
    return span?.firstFixed && span.lastFixed && same(reference.sheet, change.sheet) ? withSpan(reference, change.axis, moveSpan(change, span.first, span.last)) : reference;
  });

/** Where the first cell of a rule was, which of its cells is the first that is left, and where that one is now. */
export interface RuleStart {
  before: number;
  left: number;
  after: number;
  /** Whether the rule is for one row or column only. Its references then follow their cells, as in a formula. */
  isOne: boolean;
}

/**
 * The same for a rule that holds for many cells, such as a conditional format. Its references are written for the first
 * of them, so those without a dollar sign keep their distance to it.
 */
export function followRule(formula: string, host: string, change: Structure, start: RuleStart): string {
  const { axis } = change;
  const wrap = (place: number) => (place + LIMIT[axis]) % LIMIT[axis];
  return mapReferences(formula, (reference) => {
    const old = reference[axis];
    if (!old) return reference;
    const isMoved = same(reference.sheet ?? host, change.sheet);
    const distance = (isMoved ? start.after : start.left) - start.before;
    if (start.isOne || (old.firstFixed && old.lastFixed)) return isMoved ? withSpan(reference, axis, moveSpan(change, old.first, old.last)) : reference;
    const shift = (place: number, fixed: boolean, whenGone: number) => (fixed ? (isMoved ? (movePlace(change, place) ?? whenGone) : place) : wrap(place + distance));
    const [first, last] = [shift(old.first, old.firstFixed, change.at), shift(old.last, old.lastFixed, change.at - 1)];
    if (first === old.first && last === old.last) return reference;
    return { ...reference, [axis]: span(first, last, old.firstFixed, old.lastFixed) };
  });
}
