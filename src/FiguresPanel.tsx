import { useMemo, useState } from "react";
import { address } from "./lib/workbook.ts";
import { addressOfCells, type Cells, keyOf, labelOf, type NamedFigure, sameKey } from "./lib/named-figures.ts";
import type { OutputKind } from "./lib/kinds.ts";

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
}

/** Names cells of any workbook, so that a memo and slides can show them and be updated later. */
export function FiguresPanel({ figures, selection, suggestion, busy, unpublished, refuse, onName, onSelect, onPublish }: Props) {
  return (
    <section className="assistant" aria-label="Figures">
      <h2>Figures</h2>
      <p className="muted">Name cells to use them in a memo or on slides. When a number changes here, you can update those files.</p>
      {selection ? (
        // A new selection starts with its own suggestion.
        <NameForm key={addressOfCells(selection)} {...{ figures, selection, suggestion, busy, refuse, onName }} />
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
              <button type="button" className="button" disabled={busy} aria-label={`Remove ${figure.label}`} onClick={() => onName(figure.key, null)}>
                Remove
              </button>
            </li>
          ))}
        </ul>
      )}
      <div className="actions">
        <button type="button" className="button button-primary" disabled={busy || !!unpublished} title={unpublished ?? undefined} onClick={() => onPublish("document")}>
          Write a memo
        </button>
        <button type="button" className="button" disabled={busy || !!unpublished} title={unpublished ?? undefined} onClick={() => onPublish("slides")}>
          Make slides
        </button>
      </div>
    </section>
  );
}

function NameForm({ figures, selection, suggestion, busy, refuse, onName }: Pick<Props, "figures" | "suggestion" | "busy" | "refuse" | "onName"> & { selection: Cells }) {
  const [typed, setTyped] = useState<string | null>(null);
  const name = typed ?? suggestion;
  const key = keyOf(name);
  const existing = figures.find((figure) => key && sameKey(figure.key, key));
  const isSame = existing?.cells && addressOfCells(existing.cells) === addressOfCells(selection);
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
        if (key && !problem && !isSame && !busy) onName(key, selection);
      }}
    >
      <label htmlFor="figure-name">Name for {cells}</label>
      <span className="field-value">
        <input id="figure-name" type="text" autoComplete="off" value={name} placeholder="Such as Gross margin" aria-describedby="figure-note" onChange={(event) => setTyped(event.target.value)} />
        <button type="submit" className="button" disabled={busy || !key || !!problem || !!isSame}>
          {existing && !isSame ? "Move here" : "Add"}
        </button>
      </span>
      <span id="figure-note" className="muted">
        {isSame ? `These cells are ${existing.label} already.` : (problem ?? (existing?.cells ? `${existing.label} is ${addressOfCells(existing.cells)} now.` : kept))}
      </span>
    </form>
  );
}
