import type { Publication } from "../jobs/job.ts";
import type { Figures } from "../office/figures.ts";

/** What can be written about a workbook. */
export type OutputKind = "document" | "slides";
export type FileKind = "workbook" | OutputKind;

interface Kind {
  title: string;
  extension: string;
  mediaType: string;
  /** Files of this kind that can be opened. */
  opens: RegExp;
}

const OFFICE = "application/vnd.openxmlformats-officedocument";
export const KINDS: Record<FileKind, Kind> = {
  workbook: { title: "Workbook", extension: "xlsx", mediaType: `${OFFICE}.spreadsheetml.sheet`, opens: /\.(xlsx|xlsm|xls)$/i },
  document: { title: "Document", extension: "docx", mediaType: `${OFFICE}.wordprocessingml.document`, opens: /\.docx$/i },
  slides: { title: "Slides", extension: "pptx", mediaType: `${OFFICE}.presentationml.presentation`, opens: /\.pptx$/i },
};

export const kindOf = (fileName: string): FileKind | null =>
  (Object.keys(KINDS) as FileKind[]).find((kind) => KINDS[kind].opens.test(fileName)) ?? null;

export const addressOf = (kind: FileKind, id: string) => `#${kind}/${id}`;

export function parseAddress(hash: string): { kind: FileKind; id: string } | null {
  const [, kind, id] = /^#(workbook|document|slides)\/(.+)$/.exec(hash) ?? [];
  return kind && id ? { kind: kind as FileKind, id } : null;
}

/** The empty file a new one of this kind starts from. Edit these in Office to change how new files look. */
export async function fetchBlank(kind: FileKind): Promise<Uint8Array> {
  const response = await fetch(`/blank.${KINDS[kind].extension}`);
  if (!response.ok) throw new Error("The empty file could not be loaded. Reload the page.");
  return new Uint8Array(await response.arrayBuffer());
}

/** Makes a document or slides, from a report or empty. */
export async function createOutput(kind: OutputKind, publication: Publication | null): Promise<{ fileName: string; file: Uint8Array }> {
  const template = await fetchBlank(kind);
  const figures: Figures = publication?.figures ?? {};
  if (kind === "document") {
    const { createDocument } = await import("../office/document.ts");
    const { fileName, blocks } = publication?.document ?? { fileName: "Untitled.docx", blocks: [] };
    return { fileName, file: createDocument(template, titleOf(fileName), blocks, figures) };
  }
  const { createSlides } = await import("../office/slides.ts");
  const { fileName, slides } = publication?.slides ?? { fileName: "Untitled.pptx", slides: [{ type: "title" as const, title: "Title", subtitle: "Subtitle" }] };
  return { fileName, file: createSlides(template, titleOf(fileName), slides, figures) };
}

const titleOf = (fileName: string) => fileName.replace(/\.\w+$/, "");

export function download(file: Uint8Array, fileName: string, kind: FileKind): void {
  const link = document.createElement("a");
  link.href = URL.createObjectURL(new Blob([new Uint8Array(file)], { type: KINDS[kind].mediaType }));
  link.download = fileName;
  link.click();
  setTimeout(() => URL.revokeObjectURL(link.href), 1000);
}
