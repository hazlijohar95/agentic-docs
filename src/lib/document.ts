import { getDocument, GlobalWorkerOptions, type PDFDocumentProxy, Util } from "pdfjs-dist";
import workerUrl from "pdfjs-dist/build/pdf.worker.min.mjs?url";
import { isMediaType, MAX_FILE_BYTES } from "../../shared/extraction.ts";
import { buildPageText, type PageText, type TextRun } from "./locate.ts";

GlobalWorkerOptions.workerSrc = workerUrl;
const PDFJS_ASSETS = import.meta.env.DEV ? "/node_modules/pdfjs-dist/" : "/pdfjs/";

const MAX_IMAGE_EDGE = 2576; // Claude downscales anything larger.
const MIN_TEXT_CHARACTERS = 20; // Scans often carry a stray page number or stamp as text.

/** What has to be kept to open a document again. */
export interface StoredDocument {
  id: string;
  name: string;
  /** The bytes that are sent for extraction. */
  blob: Blob;
}

export interface SourceDocument extends StoredDocument {
  /** One entry per page; null when the page has no text layer. */
  pages: (PageText | null)[];
  view: { kind: "pdf"; pdf: PDFDocumentProxy } | { kind: "image"; bitmap: ImageBitmap };
}

export async function openDocument(file: File): Promise<SourceDocument> {
  if (!isMediaType(file.type)) throw new Error(`${file.name} is not a PDF, PNG, JPEG, WebP or GIF file.`);
  const isPdf = file.type === "application/pdf";
  if (isPdf && file.size > MAX_FILE_BYTES) throw new Error(`${file.name} is larger than 20 MB.`);
  return readDocument({ id: crypto.randomUUID(), name: file.name, blob: isPdf ? file : await prepareImage(file) });
}

/** Opens a document that `openDocument` has prepared before. */
export async function readDocument({ id, name, blob }: StoredDocument): Promise<SourceDocument> {
  if (blob.type !== "application/pdf") {
    return { id, name, blob, pages: [null], view: { kind: "image", bitmap: await createImageBitmap(blob) } };
  }
  const pdf = await getDocument({
    data: await blob.arrayBuffer(),
    cMapUrl: `${PDFJS_ASSETS}cmaps/`,
    standardFontDataUrl: `${PDFJS_ASSETS}standard_fonts/`,
    wasmUrl: `${PDFJS_ASSETS}wasm/`,
    iccUrl: `${PDFJS_ASSETS}iccs/`,
  }).promise;
  const pages: (PageText | null)[] = [];
  for (let number = 1; number <= pdf.numPages; number += 1) pages.push(await readPageText(pdf, number));
  return { id, name, blob, pages, view: { kind: "pdf", pdf } };
}

async function readPageText(pdf: PDFDocumentProxy, number: number): Promise<PageText | null> {
  const page = await pdf.getPage(number);
  const viewport = page.getViewport({ scale: 1 });
  const { items } = await page.getTextContent();
  const runs: TextRun[] = [];
  for (const item of items) {
    if (!("str" in item) || !item.str) continue;
    // The run's own box, carried through the page transform so that rotated pages line up too.
    const transform = Util.transform(viewport.transform, item.transform);
    const size = Math.hypot(item.transform[2], item.transform[3]) || item.height;
    const along = Math.hypot(item.transform[0], item.transform[1]) || 1;
    const across = Math.hypot(item.transform[2], item.transform[3]) || 1;
    const corners = [
      [0, -0.2 * size],
      [item.width, -0.2 * size],
      [0, 0.85 * size],
      [item.width, 0.85 * size],
    ].map(([x, y]) => {
      const [u, v] = [x! / along, y! / across];
      return [transform[0] * u + transform[2] * v + transform[4], transform[1] * u + transform[3] * v + transform[5]] as const;
    });
    const xs = corners.map(([x]) => x);
    const ys = corners.map(([, y]) => y);
    const [x, y] = [Math.min(...xs), Math.min(...ys)];
    runs.push({ text: item.str, x, y, width: Math.max(...xs) - x, height: Math.max(...ys) - y });
  }
  const text = buildPageText(runs);
  return text.glyphs.length >= MIN_TEXT_CHARACTERS ? text : null;
}

async function prepareImage(file: File): Promise<Blob> {
  const bitmap = await createImageBitmap(file);
  const scale = Math.min(1, MAX_IMAGE_EDGE / Math.max(bitmap.width, bitmap.height));
  // Drawing the image applies its rotation tag, so Claude and the person see it the same way up.
  const canvas = new OffscreenCanvas(Math.round(bitmap.width * scale), Math.round(bitmap.height * scale));
  const context = canvas.getContext("2d");
  if (!context) throw new Error("This browser can't prepare the image.");
  context.fillStyle = "white";
  context.fillRect(0, 0, canvas.width, canvas.height);
  context.drawImage(bitmap, 0, 0, canvas.width, canvas.height);
  bitmap.close();
  return canvas.convertToBlob({ type: "image/jpeg", quality: 0.92 });
}
