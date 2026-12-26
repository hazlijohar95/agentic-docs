import { useEffect, useMemo, useState } from "react";
import { address, type Workbook } from "./lib/workbook.ts";
import type { FoundFigure } from "./lib/find-figures.ts";
import { addressOfCells, type Cells, keyOf, labelOf, type NamedFigure, sameKey } from "./lib/named-figures.ts";
import { addressOf, type OutputKind } from "./lib/kinds.ts";
import { listFiles, type SavedFile } from "./lib/saved.ts";
import type { Figures } from "./office/figures.ts";
import { StartPanel } from "./StartPanel.tsx";

interface Props {
  figures: NamedFigure[];
  selection: Cells | null;
  /** A name to offer for the selected cells. */
  suggestion: string;
  busy: boolean;
  /** Why nothing can be written from this workbook yet, or null. */
  unpublished: string | null;
  /** Returns why the cells can't be used under this key, or null. */
  refuse: (key: string, cells: Cells) => string | null;
  /** Points a name at cells, or removes it. */
  onName: (key: string, cells: Cells | null) => void;
  onSelect: (cells: Cells) => void;
  onPublish: (kind: OutputKind) => void;
  /** The id of the workbook. */
  workbook: string;
  /** What is open beside the workbook, or null. */
  output: OutputKind | null;
  /** Everything that can be written from the workbook, also the figures of its report. */
  published: Figures;
  /** Puts a figure in the file beside the workbook. With cells, they get the name first. */
  onInsert: (key: string, cells: Cells | null) => void;
  /** Numbers to start from while nothing is named, or null. */
  start: { workbook: Workbook; found: FoundFigure[] } | null;
  onStart: (kind: OutputKind, figures: FoundFigure[], about: string) => void;
}

const PLACES: Record<OutputKind, { button: string; help: string }> = {
  document: { button: "Insert in document", help: "Change a number here, and the document offers the update. To add one, click in the document where it should go, select its cells here and insert them." },
  slides: { button: "Insert on slide", help: "Change a number here, and the slides offer the update. To add one, go to a slide, select its cells here and insert them." },
};

/** Names cells of any workbook, so that a memo and slides can show them and be updated later. */
export function FiguresPanel({ figures, selection, suggestion, busy, unpublished, refuse, onName, onSelect, onPublish, workbook, output, published, onInsert, start, onStart }: Props) {
  const own = Object.entries(published).filter(([key]) => !figures.some((figure) => figure.key === key));
  return (
    <section className="assistant" aria-label="Figures">
      {start ? (
        <StartPanel {...start} busy={busy} onSelect={onSelect} onStart={onStart} />
      ) : (
        <>
          <h2>Figures</h2>
          <p className="muted">{output ? PLACES[output].help : "Name cells to use them in a memo or on slides. When a number changes here, you can update those files."}</p>
        </>
      )}
      {selection ? (
        // A new selection starts with its own suggestion.
        <NameForm key={addressOfCells(selection)} {...{ figures, selection, suggestion, busy, refuse, onName, output, onInsert }} />
      ) : (
        <p>Select cells in the sheet first.</p>
      )}
      {figures.length > 0 && (
        <ul className="figure-list" aria-label="Named figures">
          {figures.map((figure) => (
            <li key={figure.key}>
              <button type="button" className="figure-item" disabled={!figure.cells} title="Show in the sheet" onClick={() => figure.cells && onSelect(figure.cells)}>
                <strong>{figure.label}</strong>
                {figure.problem ? <span className="figure-problem">{figure.problem}</span> : <span>{Array.isArray(figure.content) ? `Table with ${figure.content.length} rows` : figure.content}</span>}
                {figure.cells && <span className="muted">{addressOfCells(figure.cells)}</span>}
              </button>
              {output && (
                <button type="button" className="button" disabled={busy || !published[figure.key]} aria-label={`Insert ${figure.label}`} onClick={() => onInsert(figure.key, null)}>
                  Insert
                </button>
              )}
              <button type="button" className="button" disabled={busy} aria-label={`Remove ${figure.label}`} onClick={() => onName(figure.key, null)}>
                Remove
              </button>
            </li>
          ))}
        </ul>
      )}
      {output && own.length > 0 && (
        <>
          <h3>From the report</h3>
          <ul className="figure-list" aria-label="Figures of the report">
            {own.map(([key, { label, content }]) => (
              <li key={key}>
                <span className="figure-item">
                  <strong>{label}</strong>
                  <span>{Array.isArray(content) ? `Table with ${content.length} rows` : content}</span>
                </span>
                <button type="button" className="button" disabled={busy} aria-label={`Insert ${label}`} onClick={() => onInsert(key, null)}>
                  Insert
                </button>
              </li>
            ))}
          </ul>
        </>
      )}
      {!output && <FilesMade workbook={workbook} />}
      {!start && <div className="actions">
        <button type="button" className={output ? "button" : "button button-primary"} disabled={busy || !!unpublished} title={unpublished ?? undefined} onClick={() => onPublish("document")}>
          Write a memo
        </button>
        <button type="button" className="button" disabled={busy || !!unpublished} title={unpublished ?? undefined} onClick={() => onPublish("slides")}>
          Make slides
        </button>
      </div>}
    </section>
  );
}

/** The documents and slides that take figures from this workbook. */
function FilesMade({ workbook }: { workbook: string }) {
  const [files, setFiles] = useState<SavedFile[]>([]);
  useEffect(() => {
    let current = true;
    const show = (saved: SavedFile[]) => current && setFiles(saved.filter((file) => file.kind !== "workbook" && file.source === workbook));
    listFiles().then(show, () => show([]));
    return () => {
      current = false;
    };
  }, [workbook]);
  if (!files.length) return null;
  return (
    <>
      <h3>Files with these figures</h3>
      <ul className="figure-list">
        {files.map(({ id, kind, fileName }) => (
          <li key={id}>
            <a className="figure-item" href={addressOf(kind, id)}>
              {fileName}
            </a>
          </li>
        ))}
      </ul>
    </>
  );
}

function NameForm({ figures, selection, suggestion, busy, refuse, onName, output, onInsert }: Pick<Props, "figures" | "suggestion" | "busy" | "refuse" | "onName" | "output" | "onInsert"> & { selection: Cells }) {
  const [typed, setTyped] = useState<string | null>(null);
  const cellsName = addressOfCells(selection);
  const named = figures.find(({ cells }) => cells && addressOfCells(cells) === cellsName);
  const name = typed ?? named?.label ?? suggestion;
  const key = keyOf(name);
  const existing = figures.find((figure) => key && sameKey(figure.key, key));
  const isSame = !!existing?.cells && addressOfCells(existing.cells) === cellsName;
  const problem = useMemo(() => (key ? refuse(key, selection) : name.trim() ? "Use letters or digits." : null), [key, name, refuse, selection]);
  // Excel only takes letters, digits and underscores, so people see what is left of what they typed.
  const kept = key && labelOf(key) !== name.trim() ? `It will be called ${labelOf(key)}.` : null;
  const { start, end } = selection;
  const cells = `${address(start.row, start.col)}${start.row === end.row && start.col === end.col ? "" : `:${address(end.row, end.col)}`}`;
  return (
    <form
      className="field"
      onSubmit={(event) => {
        event.preventDefault();
        if (!key || problem || busy) return;
        if (output && (isSame || !existing)) onInsert(existing?.key ?? key, isSame ? null : selection);
        else if (!isSame) onName(key, selection);
      }}
    >
      <label htmlFor="figure-name">Name for {cells}</label>
      <span className="field-value">
        <input id="figure-name" type="text" autoComplete="off" value={name} placeholder="Such as Gross margin" aria-describedby="figure-note" onChange={(event) => setTyped(event.target.value)} />
        <button type={output ? "button" : "submit"} className="button" disabled={busy || !key || !!problem || isSame} onClick={() => output && key && onName(key, selection)}>
          {existing && !isSame ? "Move here" : "Add"}
        </button>
      </span>
      {output && (
        <button type="submit" className="button button-primary" disabled={busy || !key || !!problem || (!!existing && !isSame)}>
          {PLACES[output].button}
        </button>
      )}
      <span id="figure-note" className="muted">
        {isSame ? `These cells are ${existing.label} already.` : (problem ?? (existing?.cells ? `${existing.label} is ${addressOfCells(existing.cells)} now.` : kept))}
      </span>
    </form>
  );
}
