import { SAMPLE_COMPANY } from "../lib/sample.ts";
import { comparisonJob, type Line } from "./comparison.ts";

const PERIODS = ["Jan 2026", "Feb 2026", "Mar 2026"];

export const SAMPLE_ACTUALS: Line[] = [
  ["4000", "Subscriptions", "Revenue", 412_000, 418_500, 431_200],
  ["4100", "Services", "Revenue", 96_000, 71_400, 58_300],
  ["5000", "Hosting", "Cost", 61_200, 63_900, 74_800],
  ["5100", "Customer support", "Cost", 48_000, 48_600, 49_100],
  ["6000", "Salaries", "Cost", 236_000, 236_000, 241_500],
  ["6100", "Marketing", "Cost", 38_400, 52_700, 61_900],
  ["6200", "Travel", "Cost", 9_800, 6_100, 7_400],
  ["6300", "Software", "Cost", 21_300, 21_900, 22_400],
  ["6400", "Rent", "Cost", 18_500, 18_500, 18_500],
  ["6500", "Recruitment", "Cost", 0, 14_200, 9_600],
];
// Recruitment is missing here on purpose, so that the sample has a problem for the checks to find.
const SAMPLE_BUDGET: Line[] = [
  ["4000", "Subscriptions", "Revenue", 405_000, 412_000, 420_000],
  ["4100", "Services", "Revenue", 90_000, 90_000, 90_000],
  ["5000", "Hosting", "Cost", 60_000, 61_000, 62_000],
  ["5100", "Customer support", "Cost", 48_000, 48_000, 48_000],
  ["6000", "Salaries", "Cost", 238_000, 238_000, 238_000],
  ["6100", "Marketing", "Cost", 40_000, 40_000, 40_000],
  ["6200", "Travel", "Cost", 12_000, 12_000, 12_000],
  ["6300", "Software", "Cost", 21_000, 21_000, 21_000],
  ["6400", "Rent", "Cost", 18_500, 18_500, 18_500],
];

export const budgetVsActual = comparisonJob({
  id: "budget-vs-actual",
  title: "Budget vs actual",
  detail: "Compare results with the plan and explain the differences.",
  fileName: "Budget vs actual.xlsx",
  basis: {
    name: "Budget",
    words: { heading: "Budget", than: "budget", the: "the budget", none: "no budget" },
    over: "over budget",
    under: "under budget",
    unmatched: "spent without a budget",
    matching: { title: "Every actual account has a budget", detail: "has no budget line." },
    periods: { title: "Both sheets have the same periods", match: (actual, base) => actual.toLowerCase() === base.toLowerCase() },
  },
  sample: {
    inputs: { company: SAMPLE_COMPANY, period: "January to March 2026", currency: "USD", amount: 10_000, share: 0.05 },
    actuals: { periods: PERIODS, lines: SAMPLE_ACTUALS },
    base: { periods: PERIODS, lines: SAMPLE_BUDGET },
  },
});
