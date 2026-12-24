import type { ColumnKind } from "../../shared/extraction.ts";

const PLAIN_NUMBER = /^-?\d+(\.\d+)?$/;
const ISO_DATE = /^(\d{4})-(\d{2})-(\d{2})$/;
const MONTHS = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"];

/** Returns why a value disagrees with the text it was read from, or null when they agree. */
export function findDisagreement(kind: ColumnKind, value: string, quote: string): string | null {
  if (kind === "number") return compareNumber(value, quote);
  if (kind === "date") return compareDate(value, quote);
  const fold = (text: string) => text.normalize("NFKC").toLowerCase().replace(/\s/g, "");
  return fold(value) === fold(quote) ? null : "The text differs from the document.";
}

function compareNumber(value: string, quote: string): string | null {
  if (!PLAIN_NUMBER.test(value)) return "This is not a number.";
  const printed = readPrintedNumber(quote);
  if (!printed) return "The quoted text has no single number.";
  if (!printed.magnitudes.includes(Math.abs(Number(value)))) return "The number differs from the document.";
  if (Number(value) !== 0 && value.startsWith("-") !== printed.negative) return "The minus sign differs from the document.";
  return null;
}

function readPrintedNumber(quote: string): { magnitudes: number[]; negative: boolean } | null {
  const text = quote.normalize("NFKC").replace(/[\u2212\u2013]/g, "-");
  const figures = text.match(/\d(?:[\d.,' ]*\d)?/g);
  if (figures?.length !== 1) return null;
  const figure = figures[0].replace(/[ ']/g, "");
  const negative = /\(.*\d.*\)/.test(text) || /-[^\d]*\d/.test(text) || /\d[^\d]*-\s*$/.test(text);

  const lastSeparator = Math.max(figure.lastIndexOf("."), figure.lastIndexOf(","));
  const grouped = Number(figure.replace(/[.,]/g, ""));
  if (lastSeparator === -1) return { magnitudes: [grouped], negative };
  const decimal = Number(`${figure.slice(0, lastSeparator).replace(/[.,]/g, "")}.${figure.slice(lastSeparator + 1)}`);
  const separator = figure[lastSeparator]!;
  const digitsAfter = figure.length - lastSeparator - 1;
  const repeated = figure.indexOf(separator) !== lastSeparator;
  if (repeated) return { magnitudes: [grouped], negative };
  // "1,250" and "1.250" can each mean 1250 or 1.25. Anything other than three digits is a decimal part.
  const mixed = /[.,]/.test(figure.slice(0, lastSeparator));
  return { magnitudes: digitsAfter === 3 && !mixed ? [grouped, decimal] : [decimal], negative };
}

/**
 * Reads an amount someone typed or exported as text, or null when it isn't clearly one. "1.250" is refused, because it
 * can be 1250 or 1.25, and so are "Cr" and "Dr", whose sign depends on the account.
 */
export function readAmount(text: string): number | null {
  const plain = text.normalize("NFKC").trim();
  const unit = plain.replace(/[\d.,'()\s+\-\u2212\u2013]/g, "");
  if (/^(cr|dr)$/i.test(unit) || !/^([A-Z]{2,3}|[A-Z]{0,2}\p{Sc})?$/u.test(unit)) return null;
  if (/\d[ ']\d/.test(plain) && !/(?<!\d)\d{1,3}([ ']\d{3})+(?!\d)/.test(plain)) return null;
  const printed = readPrintedNumber(plain);
  if (!printed) return null;
  const [first, second] = printed.magnitudes;
  if (first === undefined) return null;
  let amount = first;
  if (second !== undefined && !plain.includes(",")) {
    if (/(?<!\d)[1-9]\d{0,2}\.\d{3}(?!\d)/.test(plain)) return null;
    amount = second;
  }
  return printed.negative && amount ? -amount : amount;
}

function compareDate(value: string, quote: string): string | null {
  const parts = parseIsoDate(value);
  if (!parts) return "This is not a valid date.";
  const text = quote.toLowerCase();
  const numbers = (text.match(/\d+/g) ?? []).flatMap((digits) =>
    digits.length === 8
      ? [digits.slice(0, 4), digits.slice(4, 6), digits.slice(6), digits.slice(0, 2), digits.slice(2, 4), digits.slice(4)].map(Number)
      : [Number(digits)],
  );
  const printedYear = text.match(/(?<!\d)\d{4}(?!\d)/)?.[0];
  const namedMonth = MONTHS.findIndex((month) => new RegExp(`(?<![a-z])${month}`).test(text)) + 1;
  const monthAgrees = namedMonth ? namedMonth === parts.month : numbers.includes(parts.month);
  const yearAgrees = !printedYear || Number(printedYear) === parts.year;
  return monthAgrees && yearAgrees && numbers.includes(parts.day) ? null : "The date differs from the document.";
}

function parseIsoDate(value: string): { year: number; month: number; day: number } | null {
  const match = ISO_DATE.exec(value);
  if (!match) return null;
  const [year, month, day] = [Number(match[1]), Number(match[2]), Number(match[3])];
  const date = new Date(Date.UTC(year, month - 1, day));
  return date.getUTCMonth() === month - 1 && date.getUTCDate() === day ? { year, month, day } : null;
}

/** Days since 1899-12-30, which is how a workbook stores a date. Excel's calendar is only reliable from March 1900. */
export function toExcelDate(value: string): number | null {
  const parts = parseIsoDate(value);
  if (!parts || value < "1900-03-01") return null;
  return Date.UTC(parts.year, parts.month - 1, parts.day) / 86_400_000 + 25_569;
}

export function toNumber(value: string): number | null {
  return PLAIN_NUMBER.test(value) ? Number(value) : null;
}
