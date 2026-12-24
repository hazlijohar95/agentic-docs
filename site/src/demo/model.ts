import type { Report } from "../../../src/jobs/job.ts";

/**
 * The sample workbook of the app, and what its formulas work out. The app calculates it in its spreadsheet engine, which
 * is too large for this page. `tests/site.test.ts` checks that both give the same report.
 */
export interface Account {
  code: string;
  label: string;
  type: "Revenue" | "Cost";
  amounts: number[];
  budget: number[];
  comment: string;
}

export interface Limits {
  amount: number;
  share: number;
}

export const PERIODS = ["Jan 2026", "Feb 2026", "Mar 2026"];
export const LIMITS: Limits = { amount: 10_000, share: 0.05 };
export const BASIS = { heading: "Budget", than: "budget", the: "the budget", none: "no budget" };

const every = (amount: number) => PERIODS.map(() => amount);
const account = (code: string, label: string, type: Account["type"], amounts: number[], budget: number[], comment = ""): Account => ({ code, label, type, amounts, budget, comment });

export const SAMPLE: readonly Account[] = [
  account("4000", "Subscriptions", "Revenue", [412_000, 418_500, 431_200], [405_000, 412_000, 420_000]),
  account("4100", "Services", "Revenue", [96_000, 71_400, 58_300], every(90_000), "Two projects moved to April."),
  account("5000", "Hosting", "Cost", [61_200, 63_900, 74_800], [60_000, 61_000, 62_000], "New region opened in March."),
  account("5100", "Customer support", "Cost", [48_000, 48_600, 49_100], every(48_000)),
  account("6000", "Salaries", "Cost", [236_000, 236_000, 241_500], every(238_000)),
  account("6100", "Marketing", "Cost", [38_400, 52_700, 61_900], every(40_000), "Two trade shows instead of one."),
  account("6200", "Travel", "Cost", [9_800, 6_100, 7_400], every(12_000), "Fewer customer visits."),
  account("6300", "Software", "Cost", [21_300, 21_900, 22_400], every(21_000)),
  account("6400", "Rent", "Cost", every(18_500), every(18_500)),
  // There is no budget for it on purpose, so that a check has something to find.
  account("6500", "Recruitment", "Cost", [0, 14_200, 9_600], every(0)),
];

const add = (amounts: number[]) => amounts.reduce((sum, amount) => sum + amount, 0);
const VARIANCE = "Variance";

export function reportOf(accounts: readonly Account[], { amount, share }: Limits = LIMITS): Report {
  const lines = accounts.map(({ code, label, type, amounts, budget, comment }, index) => {
    const [actual, base] = [add(amounts), add(budget)];
    const variance = type === "Revenue" ? actual - base : base - actual;
    return {
      code,
      type,
      label,
      actual,
      base,
      variance,
      flagged: Math.abs(variance) >= amount && Math.abs(variance) >= Math.abs(base) * share && variance !== 0,
      comment,
      cell: { sheet: VARIANCE, row: index + 1, col: 5 },
      commentCell: { sheet: VARIANCE, row: index + 1, col: 8 },
    };
  });
  const total = (label: string, type: Account["type"]) => {
    const of = lines.filter((_, index) => accounts[index]!.type === type);
    return { label, actual: add(of.map(({ actual }) => actual)), base: add(of.map(({ base }) => base)), variance: add(of.map(({ variance }) => variance)) };
  };
  const [revenue, costs] = [total("Total revenue", "Revenue"), total("Total costs", "Cost")];
  return {
    title: "Budget vs actual",
    basis: BASIS,
    company: "Sample company (fictional)",
    period: "January to March 2026",
    currency: "USD",
    totals: [revenue, costs, { label: "Operating profit", actual: revenue.actual - costs.actual, base: revenue.base - costs.base, variance: revenue.variance + costs.variance }],
    lines,
  };
}
