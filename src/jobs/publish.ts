import { address, type Engine, findDifferences, readFormulas, readValue, type Workbook } from "../lib/workbook.ts";
import { jobs } from "./index.ts";
import type { Publication } from "./job.ts";

/** Why a workbook has nothing to publish. The message is written for the person who sent it. */
export class PublishError extends Error {
  readonly code: "unknown_job" | "no_report" | "unreliable_report";

  constructor(code: PublishError["code"], message: string) {
    super(message);
    this.code = code;
  }
}

/** A reason to look at the figures before relying on them. */
export interface Warning {
  code: "differs_from_saved" | "not_compared" | "can_differ_from_excel" | "check_failed";
  message: string;
  /** Where to look, such as `Variance!D2`. At most 20 cells. */
  cells: string[];
}

const MOST_CELLS = 20;
/** Functions that `engine/UPSTREAM.md` lists as giving another result than Excel without an error. */
const CAN_DIFFER = /\b(FORECAST\.ETS|SUMX2PY2|SUMX2MY2|SUMXMY2)\b/i;

/** Opens a workbook, calculates it and returns what its job says about it. Runs in the browser and in Node. */
export function publishWorkbook(engine: Engine, bytes: Uint8Array): { publication: Publication; warnings: Warning[] } {
  const workbook = engine.Workbook.fromBytes(bytes);
  try {
    const warnings = calculateAndCompare(workbook);
    const job = jobs.find((job) => job.recognizes(workbook));
    if (!job) throw new PublishError("unknown_job", `This workbook wasn't made for a job this version knows. It knows: ${jobs.map(({ title }) => title).join(", ")}.`);
    const report = job.report(workbook);
    if (!report?.totals.length) throw new PublishError("no_report", `The report of this ${job.title.toLowerCase()} workbook isn't finished. Open it in Agentic Docs and run "${job.commands[0]?.title}".`);
    const problem = job.problem(workbook);
    if (problem) throw new PublishError("unreliable_report", problem.message);

    for (const { title, passed, detail, cell } of job.checks(workbook)) {
      if (!passed) warnings.push({ code: "check_failed", message: `${title}: ${detail}`, cells: cell ? [nameOf(cell)] : [] });
    }
    return { publication: job.publish(report), warnings };
  } finally {
    try {
      workbook.free();
    } catch {
      // The engine crashed on this workbook and can't free it. The error it gave then is the one to report.
    }
  }
}

/** Calculates a workbook that was just opened, and says where its results may not be those of the program that saved it. */
export function calculateAndCompare(workbook: Workbook): Warning[] {
  const formulas = readFormulas(workbook);
  const differences = findDifferences(workbook);
  const warnings: Warning[] = [];
  const warn = (code: Warning["code"], message: string, cells: Cell[]) => void warnings.push({ code, message, cells: cells.slice(0, MOST_CELLS).map(nameOf) });
  const [first] = differences;
  if (first) {
    warn("differs_from_saved", `${count(differences, "calculates", "calculate")} differently here than in the saved file. ${nameOf(first)} was saved as ${first.saved ?? "empty"} and is ${first.here ?? "empty"} here.`, differences);
  }
  const different = new Set(differences.map(nameOf));
  const notCompared = formulas.filter((cell) => cell.saved === null && !different.has(nameOf(cell)) && hasResult(workbook, cell));
  if (notCompared.length) warn("not_compared", `${count(notCompared, "has", "have")} no result in the saved file, so there was nothing to compare with.`, notCompared);
  const known = formulas.filter(({ formula }) => CAN_DIFFER.test(formula));
  if (known.length) warn("can_differ_from_excel", `${count(known, "uses", "use")} a function that can give another result here than in Excel.`, known);
  return warnings;
}

interface Cell {
  sheet: string;
  row: number;
  col: number;
}

export const nameOf = ({ sheet, row, col }: Cell) => `${sheet}!${address(row, col)}`;
const hasResult = (workbook: Workbook, { sheet, row, col }: Cell) => readValue(workbook.getSheetByName(sheet), row, col) !== null;
const count = (cells: Cell[], one: string, many: string) => (cells.length === 1 ? `1 formula ${one}` : `${cells.length} formulas ${many}`);
