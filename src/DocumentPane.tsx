import { useRef, useState } from "react";
import type { SourceDocument } from "./lib/document.ts";
import type { ReviewCell } from "./lib/review.ts";
import { PageView } from "./PageView.tsx";

export interface Extracting {
  documentId: string;
  rows: number;
  cancel: () => void;
}

interface Props {
  documents: SourceDocument[];
  active: SourceDocument | null;
  page: number;
  highlight: ReviewCell | null;
  extracting: Extracting | null;
  /** Who gets the file when it is extracted, or null when a model has to be chosen first. */
  recipient: string | null;
  onChooseModel: () => void;
  onOpen: (files: File[]) => void;
  onActivate: (document: SourceDocument) => void;
  onPage: (page: number) => void;
  onExtract: (instructions: string) => void;
}

export function DocumentPane({ documents, active, page, highlight, extracting, recipient, onChooseModel, onOpen, onActivate, onPage, onExtract }: Props) {
  const picker = useRef<HTMLInputElement>(null);
  const [instructions, setInstructions] = useState("");
  const choose = () => picker.current?.click();

  return (
    <section className="document" aria-label="Source document">
      <input
        ref={picker}
        type="file"
        hidden
        multiple
        accept="application/pdf,image/png,image/jpeg,image/webp,image/gif"
        onChange={(event) => {
          onOpen([...(event.target.files ?? [])]);
          event.target.value = "";
        }}
      />
      {!active ? (
        <button type="button" className="dropzone" onClick={choose}>
          <strong>Drop a document here</strong>
          <span>or choose a PDF or image, up to 20 MB</span>
        </button>
      ) : (
        <>
          <div className="document-bar">
            <div className="tabs">
              {documents.map((item) => (
                <button key={item.id} type="button" className="tab" aria-pressed={item === active} title={item.name} onClick={() => onActivate(item)}>
                  {item.name}
                </button>
              ))}
            </div>
            <button type="button" className="button" onClick={choose}>
              Add
            </button>
          </div>
          <PageView key={active.id} source={active} page={page} highlight={highlight} />
          {active.pages.length > 1 && (
            <div className="pager">
              <button type="button" className="button" disabled={page <= 1} onClick={() => onPage(page - 1)}>
                Previous
              </button>
              <span>
                Page {page} of {active.pages.length}
              </span>
              <button type="button" className="button" disabled={page >= active.pages.length} onClick={() => onPage(page + 1)}>
                Next
              </button>
            </div>
          )}
          <form
            className="extract"
            onSubmit={(event) => {
              event.preventDefault();
              onExtract(instructions);
            }}
          >
            {extracting ? (
              <>
                <p className="extract-status" role="status">
                  <span className="spinner" />
                  {extracting.rows ? `Reading: ${extracting.rows} rows so far` : "Reading the document"}
                </p>
                <button type="button" className="button" onClick={extracting.cancel}>
                  Cancel
                </button>
              </>
            ) : (
              <>
                <input
                  type="text"
                  value={instructions}
                  maxLength={2000}
                  aria-label="What to extract"
                  placeholder="Optional: only the line items, with the invoice number"
                  onChange={(event) => setInstructions(event.target.value)}
                />
                <button type="submit" className="button button-primary" disabled={!recipient}>
                  Extract tables
                </button>
              </>
            )}
          </form>
          <p className="fine-print">
            {recipient ? (
              `Extracting sends this file to ${recipient}.`
            ) : (
              <>
                Extracting uses AI, with your own key or a model on your computer.{" "}
                <button type="button" className="link" onClick={onChooseModel}>
                  Choose a model
                </button>
              </>
            )}
          </p>
        </>
      )}
    </section>
  );
}
