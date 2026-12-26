import type { CellContent, Edit, Workbook } from "../lib/workbook.ts";
import type { Block } from "../office/document.ts";
import type { Figures } from "../office/figures.ts";
import type { Slide } from "../office/slides.ts";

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

export interface Problem {
  message: string;
  cell: CellRef;
}

/** How to name what the actuals are compared with. */
export interface BasisWords {
  /** As a heading: Budget, Last year. */
  heading: string;
  /** After "better than": budget, last year. */
  than: string;
  /** After "compare with": the budget, last year. */
  the: string;
  /** Instead of a percentage when there is nothing to compare with. */
  none: string;
}

export interface Comparison {
  label: string;
  actual: number;
  /** The amount it is compared with. */
  base: number;
  /** Positive is better, for revenue and for costs. */
  variance: number;
}

export interface Report {
  title: string;
  basis: BasisWords;
  company: string;
  period: string;
  currency: string;
  totals: Comparison[];
  lines: (Comparison & { flagged: boolean; comment: string; cell: CellRef; commentCell: CellRef })[];
}

/** The result of a job as a Word document and as slides. Both take their figures from the same list, by key. */
export interface Publication {
  figures: Figures;
  document: { fileName: string; blocks: Block[] };
  slides: { fileName: string; slides: Slide[] };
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
  /** Sheets that a command makes again. A cell there can hold another account afterwards, so it can't be named as a figure. */
  rebuilt: string[];
  /** The first rows and columns of a sheet that the job finds by their place, so none can be added or taken out there. */
  fixed: { sheet: string; rows: number; cols: number }[];
  inputs: InputField[];
  /** Why a program can't write this in a cell the job reads, as the end of a sentence that starts with the cell, or null. */
  refuseContent: (cell: CellRef, content: CellContent, before: CellContent) => string | null;
  checks: (workbook: Workbook) => Check[];
  /** Null until the workbook has what the report needs. */
  report: (workbook: Workbook) => Report | null;
  /** Why the report can't be trusted, such as a cell with an error where it needs an amount, or null. Nothing is written from it then. */
  problem: (workbook: Workbook) => Problem | null;
  /** What to write about the report. The figures in a document or on slides are refreshed from this later. */
  publish: (report: Report) => Publication;
}
