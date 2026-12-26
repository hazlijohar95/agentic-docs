import { readFile } from "node:fs/promises";
import { initWasm } from "@extend-ai/react-xlsx/vanilla";
import { PublishError, publishWorkbook, type Warning } from "../src/jobs/publish.ts";
import { createDocument } from "../src/office/document.ts";
import { type LinkedChange, type OutputFormat, refreshFigures } from "../src/office/refresh.ts";
import { createSlides } from "../src/office/slides.ts";
import { openArchive } from "./archive.ts";
import { OfficeError } from "./office-error.ts";

export type OfficeTask =
  | { action: "create"; workbook: Uint8Array; /** Its file name, for the title of what is made from it. */ workbookName: string; format: OutputFormat }
  | { action: "compare" | "update"; workbook: Uint8Array; /** A memo or slides, and its name. */ file: Uint8Array; name: string };

export interface OfficeResult {
  /** Null when only comparing. */
  file: { name: string; format: OutputFormat; bytes: Uint8Array } | null;
  /** How many linked figures the memo or slides have. */
  linked: number;
  /** The linked figures that differed from the workbook. */
  changes: LinkedChange[];
  warnings: Warning[];
}

export const asset = async (path: string) => new Uint8Array(await readFile(new URL(`../${path}`, import.meta.url)));

/**
 * The whole API as one function from files to files, without HTTP. It takes files from strangers and blocks while it
 * works, so a server calls it through `createRunner`.
 */
export async function runOffice(task: OfficeTask): Promise<OfficeResult> {
  const workbook = openWorkbook(task.workbook);
  if (task.action === "create") {
    const { publication, warnings } = await publish(workbook, task.workbookName);
    const { figures, document, slides } = publication;
    const { format } = task;
    const { fileName: name } = format === "docx" ? document : slides;
    const [template, title] = [await asset(`public/blank.${format}`), name.replace(/\.\w+$/, "")];
    const bytes = format === "docx" ? createDocument(template, title, document.blocks, figures) : createSlides(template, title, slides.slides, figures);
    return { file: { name, format, bytes }, linked: refreshFigures(format, bytes, figures).linked, changes: [], warnings };
  }

  // Opened before the workbook is calculated, so that a wrong file is refused at once.
  const { bytes, format } = openOutput(task.file);
  // The title is only for new files.
  const { publication, warnings } = await publish(workbook, "");
  const { file, linked, changes } = reading("file", () => refreshFigures(format, bytes, publication.figures));
  // Without this, a memo that lost its links would look as if it were up to date.
  if (!linked) throw new OfficeError("no_linked_figures", "No figure in this file is linked to a workbook, so there is nothing to compare. Only files made by Agentic Docs have these links.");
  return { file: task.action === "update" ? { name: task.name, format, bytes: file } : null, linked, changes, warnings };
}

async function publish(workbook: Uint8Array, name: string) {
  const engine = await initWasm(await asset("src/engine/duke_sheets.wasm"));
  return reading("workbook", () => publishWorkbook(engine, workbook, name));
}

function openWorkbook(file: Uint8Array): Uint8Array {
  const { bytes, format } = reading("workbook", () => openArchive(file, "workbook"));
  if (format !== "xlsx") throw new OfficeError("wrong_file_type", "The workbook has to be an Excel file (.xlsx or .xlsm).");
  return bytes;
}

function openOutput(file: Uint8Array): { bytes: Uint8Array; format: OutputFormat } {
  const { bytes, format } = reading("file", () => openArchive(file, "file"));
  if (format !== "docx" && format !== "pptx") throw new OfficeError("wrong_file_type", "The file has to be a Word document (.docx) or PowerPoint slides (.pptx).");
  return { bytes, format };
}

/** Whatever goes wrong while reading an uploaded file is about that file. Its details can quote the content, so they stay here. */
export function reading<T>(name: string, read: () => T): T {
  try {
    return read();
  } catch (error) {
    if (error instanceof OfficeError) throw error;
    // The engine stops like this when it runs out of memory or nests too deep.
    if (error instanceof WebAssembly.RuntimeError) throw new OfficeError("too_complex", `The ${name} has formulas that take more memory than this server allows.`);
    if (error instanceof PublishError) throw new OfficeError(error.code, error.message);
    throw new OfficeError("unreadable_file", `The ${name} is damaged or has content that can't be read.`);
  }
}
