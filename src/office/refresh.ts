import * as document from "./document.ts";
import { compareFigures, type FigureChange, type Figures } from "./figures.ts";
import * as slides from "./slides.ts";

export type OutputFormat = "docx" | "pptx";

export interface LinkedChange extends FigureChange {
  /**
   * outdated: an update writes the workbook's figure.
   * edited: someone typed over it, deleted it or changed it in a way that can't be updated safely, so an update leaves it alone.
   * missing: the workbook no longer has it, so an update leaves it alone.
   */
  status: "outdated" | "edited" | "missing";
}

/**
 * Brings the linked figures of a file up to date and says what happened to each one that differed. The answer comes from
 * reading the new file again, so a figure only counts as updated when the file really shows it.
 */
export function refreshFigures(format: OutputFormat, bytes: Uint8Array, figures: Figures): { file: Uint8Array; linked: number; changes: LinkedChange[] } {
  const { readFigures, writeFigures } = format === "docx" ? document : slides;
  const shown = readFigures(bytes);
  const file = writeFigures(bytes, figures);
  const written = readFigures(file);
  if (written.length !== shown.length) throw new Error("The update lost a linked figure.");
  const changes = shown.flatMap((figure, index) =>
    compareFigures([figure], figures).map((change): LinkedChange => {
      const updated = compareFigures([written[index]!], figures).length === 0;
      return { ...change, status: change.after === null ? "missing" : updated ? "outdated" : "edited" };
    }),
  );
  return { file, linked: shown.length, changes };
}
