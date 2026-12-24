import type { Edit, Workbook } from "../lib/workbook.ts";

export interface CellRef {
  sheet: string;
  row: number;
  col: number;
}

/** One change a person, or the assistant, can propose. It appears as a suggestion and in search from this definition alone. */
export interface Command {
  id: string;
  title: string;
  /** What will happen, in one sentence. */
  detail: string;
  /** Other words people use for it. */
  words: string[];
  /** The sheet to show once the change is applied. */
  sheet: string;
  /** Whether it is useful right now, which decides if it is suggested. */
  suggest: (workbook: Workbook) => boolean;
  /** Returns the reason it can't run yet, or null. */
  blocked: (workbook: Workbook) => string | null;
  edit: Edit;
}

export interface InputField extends CellRef {
  label: string;
  kind: "text" | "number" | "percent";
  help?: string;
}

export interface Check {
  title: string;
  passed: boolean;
  detail: string;
  cell?: CellRef;
}

export interface Figure {
  label: string;
  actual: number;
  budget: number;
  /** Positive is better than budget, for revenue and for costs. */
  variance: number;
}

export interface Report {
  company: string;
  period: string;
  currency: string;
  totals: Figure[];
  lines: (Figure & { flagged: boolean; comment: string; cell: CellRef })[];
}

/** A finance job: a starting workbook and what can be done with it. The screen is the same for every job. */
export interface Job {
  id: string;
  title: string;
  detail: string;
  fileName: string;
  firstSheet: string;
  create: Edit;
  /** Whether an opened workbook was made for this job, so that a downloaded file can be continued later. */
  recognizes: (workbook: Workbook) => boolean;
  commands: Command[];
  inputs: InputField[];
  checks: (workbook: Workbook) => Check[];
  /** Null until the workbook has what the report needs. */
  report: (workbook: Workbook) => Report | null;
}
