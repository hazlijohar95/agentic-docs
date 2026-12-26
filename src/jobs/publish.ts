import { address, type Engine, findDifferences, readFormulas, readValue, type Workbook } from "../lib/workbook.ts";
import { addressOfCells, type Cells, type NamedFigure, readCells, readNamedFigures, sameKey } from "../lib/named-figures.ts";
import { jobs } from "./index.ts";
import type { Structure } from "../lib/structure.ts";
import type { Job, Publication } from "./job.ts";
import { addNamed, publishNamed } from "./named-publication.ts";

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
  code: "differs_from_saved" | "not_compared" | "can_differ_from_excel" | "check_failed" | "figure_left_out";
  message: string;
  /** Where to look, such as `Variance!D2`. At most 20 cells. */
  cells: string[];
}

const MOST_CELLS = 20;
/** Functions that `engine/UPSTREAM.md` lists as giving another result than Excel without an error. */
const CAN_DIFFER = /\b(FORECAST\.ETS|SUMX2PY2|SUMX2MY2|SUMXMY2)\b/i;

/** Opens a workbook, calculates it and returns what it says. Runs in the browser and in Node. */
export function publishWorkbook(engine: Engine, bytes: Uint8Array, fileName: string): Published {
  const workbook = engine.Workbook.fromBytes(bytes);
  try {
    const warnings = calculateAndCompare(workbook);
    const published = publishOpen(workbook, fileName);
    return { ...published, warnings: [...warnings, ...published.warnings] };
  } finally {
    try {
      workbook.free();
    } catch {
      // The engine crashed on this workbook and can't free it. The error it gave then is the one to report.
    }
  }
}

interface Published {
  publication: Publication;
  warnings: Warning[];
}

/** What a calculated workbook says: the report of its job, the figures people named in it, or both. */
export function publishOpen(workbook: Workbook, fileName: string): Published {
  const job = jobs.find((job) => job.recognizes(workbook));
  const named = readNamedFigures(workbook);
  const report = job?.report(workbook);
  if (!job || !report?.totals.length) {
    const usable = named.filter(({ content }) => content !== null);
    if (usable.length) return { publication: publishNamed(fileName, usable), warnings: leftOut(named) };
    const [broken] = named;
    if (broken) throw new PublishError("unreliable_report", `The figure ${broken.label} can't be used. ${broken.problem}`);
    if (!job) throw new PublishError("unknown_job", `This workbook has no figures yet. Open it in Agentic Docs, select cells and name them as a figure. Or start with a job: ${jobs.map(({ title }) => title).join(", ")}.`);
    throw new PublishError("no_report", `The report of this ${job.title.toLowerCase()} workbook isn't finished. Open it in Agentic Docs and run "${job.commands[0]?.title}".`);
  }
  const problem = job.problem(workbook);
  if (problem) throw new PublishError("unreliable_report", problem.message);

  const publication = job.publish(report);
  // The files made from this workbook already use these keys for the report.
  const clashing = (key: string) => Object.keys(publication.figures).some((other) => sameKey(other, key));
  const checked = named.map((figure) => (clashing(figure.key) ? { ...figure, content: null, problem: "The report has a figure with the same name. Choose another one." } : figure));
  const failed = job.checks(workbook).filter(({ passed }) => !passed);
  return {
    publication: addNamed(publication, checked.filter(({ content }) => content !== null)),
    warnings: [...failed.map(({ title, detail, cell }): Warning => ({ code: "check_failed", message: `${title}: ${detail}`, cells: cell ? [nameOf(cell)] : [] })), ...leftOut(checked)],
  };
}

const leftOut = (named: NamedFigure[]): Warning[] =>
  named.flatMap(({ label, cells, problem }) => (problem === null ? [] : [{ code: "figure_left_out", message: `The figure ${label} was left out. ${problem}`, cells: cells ? [addressOfCells(cells)] : [] }]));

/** Why these cells can't become a figure under this key, or null. */
export function refuseName(workbook: Workbook, key: string, cells: Cells): string | null {
  const { problem } = readCells(workbook, cells);
  if (problem) return problem;
  const job = jobs.find((job) => job.recognizes(workbook));
  if (job?.rebuilt.includes(cells.sheet)) return `${cells.sheet} is made again whenever the figures are compared, so a name could end up on another account. Name cells on another sheet. The report's own figures are linked already.`;
  const report = job?.report(workbook);
  const own = job && report?.totals.length && !job.problem(workbook) ? Object.keys(job.publish(report).figures) : [];
  return own.some((other) => sameKey(other, key)) ? "The report has a figure with this name. Choose another one." : null;
}

/** Why a job's workbook can't get or lose rows or columns here, or null. */
export function refuseStructure(job: Job | null, { sheet, axis, at }: Structure): string | null {
  const fixed = job?.fixed.find((item) => item.sheet === sheet);
  const size = fixed && (axis === "row" ? fixed.rows : fixed.cols);
  if (!job || !size || at >= size) return null;
  const last = axis === "row" ? String(size) : address(0, size - 1).slice(0, -1);
  return `${job.title} finds its content in the first ${size === 1 ? "" : `${size} `}${axis === "row" ? "row" : "column"}${size === 1 ? "" : "s"} of ${sheet} by place, so nothing can be added or deleted there. After ${axis === "row" ? "row" : "column"} ${last} you can.`;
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
