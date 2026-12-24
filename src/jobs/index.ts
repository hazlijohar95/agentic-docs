import { budgetVsActual } from "./budget-vs-actual.ts";
import type { Job } from "./job.ts";
import { yearOnYear } from "./year-on-year.ts";

export const jobs: Job[] = [budgetVsActual, yearOnYear];

/** Shown on the home page so people can see the direction. They have no code yet. */
export const plannedJobs = [
  { title: "13-week cash forecast", detail: "See when cash gets tight, from receivables, payables and debt." },
  { title: "Month-end close", detail: "Work through reconciliations and accruals, then lock the month." },
  { title: "Product costing", detail: "Allocate costs and compare margins by product or project." },
  { title: "Investment case", detail: "Test a purchase or project with NPV, IRR and scenarios." },
  { title: "Board pack", detail: "Turn finished workbooks into slides and a memo." },
];
