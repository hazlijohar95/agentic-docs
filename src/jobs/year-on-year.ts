import { SAMPLE_COMPANY } from "../lib/sample.ts";
import { SAMPLE_ACTUALS } from "./budget-vs-actual.ts";
import { comparisonJob, type Line } from "./comparison.ts";

// Recruitment is missing here on purpose, so that the sample has a problem for the checks to find.
const SAMPLE_LAST_YEAR: Line[] = [
  ["4000", "Subscriptions", "Revenue", 341_000, 348_200, 356_900],
  ["4100", "Services", "Revenue", 82_000, 84_500, 79_000],
  ["5000", "Hosting", "Cost", 49_800, 50_600, 52_300],
  ["5100", "Customer support", "Cost", 41_000, 41_000, 42_500],
  ["6000", "Salaries", "Cost", 204_000, 204_000, 209_000],
  ["6100", "Marketing", "Cost", 36_200, 35_900, 38_800],
  ["6200", "Travel", "Cost", 11_400, 10_900, 12_600],
  ["6300", "Software", "Cost", 17_600, 17_900, 18_300],
  ["6400", "Rent", "Cost", 18_500, 18_500, 18_500],
];

/** The year in a heading such as Jan 2026, Jun '26, Jan-26, FY26 or 2025/26. */
const YEAR = /(?<!\d)20\d{2}(?!\d)|(?<=['’]|\d{4}\/|\bfy ?|\b(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[ -])\d{2}(?!\d)/gi;

/** The same heading one year later. One without a year stays as it is. */
export const yearLater = (period: string) => period.replace(YEAR, (year) => String(Number(year) + 1).padStart(year.length, "0"));

export const yearOnYear = comparisonJob({
  id: "year-on-year",
  title: "This year vs last year",
  detail: "Compare results with the same months a year ago. No budget needed.",
  fileName: "This year vs last year.xlsx",
  basis: {
    name: "Last year",
    words: { heading: "Last year", than: "last year", the: "last year", none: "nothing last year" },
    over: "more than last year",
    under: "less than last year",
    unmatched: "with nothing last year",
    matching: { title: "Every actual account is in last year too", detail: "isn't in Last year. If it is new, add it there with zero. If it had another code, use the same one on both sheets." },
    periods: { title: "Last year has the same periods, one year earlier", match: (actual, base) => actual.toLowerCase() === yearLater(base).toLowerCase() },
  },
  sample: {
    inputs: { company: SAMPLE_COMPANY, period: "January to March 2026", currency: "USD", amount: 10_000, share: 0.05 },
    actuals: { periods: ["Jan 2026", "Feb 2026", "Mar 2026"], lines: SAMPLE_ACTUALS },
    base: { periods: ["Jan 2025", "Feb 2025", "Mar 2025"], lines: SAMPLE_LAST_YEAR },
  },
});
