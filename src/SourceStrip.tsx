import type { SourcedCell } from "./lib/sheet.ts";

interface Props {
  address: string | null;
  sourced: SourcedCell | null;
  /** Whether the cell still holds the inserted value. */
  unchanged: boolean;
  documentName: string | null;
  remaining: number;
  onConfirm: () => void;
  onNext: () => void;
}

/** Explains the selected cell: where its value came from and whether it needs a look. */
export function SourceStrip({ address, sourced, unchanged, documentName, remaining, onConfirm, onNext }: Props) {
  return (
    <div className="strip">
      <div className="strip-text" aria-live="polite">
        {sourced ? (
          <>
            <strong>{address}</strong>
            <q>{sourced.source.quote || "no source text"}</q>
            <span className="strip-place">
              {documentName}, page {sourced.source.page}
            </span>
            <span className={unchanged && sourced.source.status === "check" && !sourced.confirmed ? "is-check" : undefined}>
              {describe(sourced, unchanged)}
            </span>
          </>
        ) : (
          <span>{address ? `${address} has no source document.` : "Select a cell to see its source."}</span>
        )}
      </div>
      {sourced && unchanged && sourced.source.status !== "matched" && !sourced.confirmed && (
        <button type="button" className="button" onClick={onConfirm}>
          Mark as correct
        </button>
      )}
      {remaining > 0 && (
        <button type="button" className="button button-check" onClick={onNext}>
          {remaining} to check
        </button>
      )}
    </div>
  );
}

function describe({ source, confirmed }: SourcedCell, unchanged: boolean): string {
  if (!unchanged) return "Changed in the sheet since it was extracted.";
  if (confirmed) return "You marked this as correct.";
  if (source.status === "matched") return "Matches the document.";
  return source.reason ?? "Read from an image. Compare it by eye.";
}
