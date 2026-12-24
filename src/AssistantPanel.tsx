import type { Check, Command } from "./jobs/job.ts";
import type { CellChange } from "./lib/workbook.ts";

const SHOWN_ROWS = 8;

export interface Proposal {
  command: Command;
  changes: CellChange[];
}

interface Props {
  suggestions: Command[];
  failedChecks: Check[];
  proposal: Proposal | null;
  busy: boolean;
  onPropose: (command: Command) => void;
  onApply: () => void;
  onCancel: () => void;
  onOpenChecks: () => void;
  onOpenDocuments: () => void;
  onAsk: () => void;
}

/** Suggests the next step and shows exactly what it would change before anything is written. */
export function AssistantPanel(props: Props) {
  const { suggestions, failedChecks, proposal, busy } = props;
  if (proposal) return <ProposalView {...props} proposal={proposal} />;
  return (
    <section className="assistant" aria-label="Assistant">
      <h2>Next step</h2>
      {suggestions.map((command) => (
        <button key={command.id} type="button" className="card" disabled={busy} onClick={() => props.onPropose(command)}>
          <strong>{command.title}</strong>
          <span>{command.detail}</span>
        </button>
      ))}
      {!suggestions.length && failedChecks.length > 0 && (
        <button type="button" className="card" onClick={props.onOpenChecks}>
          <strong>
            {failedChecks.length} {failedChecks.length === 1 ? "check needs" : "checks need"} attention
          </strong>
          <span>{failedChecks[0]!.detail}</span>
        </button>
      )}
      {!suggestions.length && !failedChecks.length && (
        <button type="button" className="card" onClick={props.onOpenDocuments}>
          <strong>Add figures from a document</strong>
          <span>Turn a PDF, scan or photo into rows in this workbook.</span>
        </button>
      )}
      <button type="button" className="link" onClick={props.onAsk}>
        See everything you can do
      </button>
    </section>
  );
}

function ProposalView({ proposal: { command, changes }, busy, onApply, onCancel }: Props & { proposal: Proposal }) {
  const rows = groupByRow(changes);
  const sheets = [...new Set(changes.map(({ sheet }) => sheet))].join(", ");
  return (
    <section className="assistant" aria-label="Proposed change">
      <h2>{command.title}</h2>
      <p>{command.detail}</p>
      {changes.length ? (
        <>
          <p>
            <strong>
              {changes.length} {changes.length === 1 ? "cell changes" : "cells change"}
            </strong>{" "}
            on {sheets}. Nothing is written until you apply it.
          </p>
          <ul className="changes">
            {rows.slice(0, SHOWN_ROWS).map((cells) => (
              <li key={`${cells[0]!.sheet} ${cells[0]!.row}`}>
                <span className="change-row">{cells[0]!.row + 1}</span>
                <span className="change-cells">
                  {cells.map(({ col, before, shown }) => (
                    <span key={col}>
                      {before !== null && <del>{before}</del>} {shown || <em>empty</em>}
                    </span>
                  ))}
                </span>
              </li>
            ))}
          </ul>
          {rows.length > SHOWN_ROWS && <p className="muted">and {rows.length - SHOWN_ROWS} more rows</p>}
        </>
      ) : (
        <p>This would change nothing.</p>
      )}
      <div className="actions">
        <button type="button" className="button button-primary" disabled={busy || !changes.length} onClick={onApply}>
          Apply
        </button>
        <button type="button" className="button" onClick={onCancel}>
          Cancel
        </button>
      </div>
    </section>
  );
}

function groupByRow(changes: CellChange[]): CellChange[][] {
  const rows = new Map<string, CellChange[]>();
  for (const change of changes) {
    const key = `${change.sheet}\n${change.row}`;
    const row = rows.get(key);
    if (row) row.push(change);
    else rows.set(key, [change]);
  }
  return [...rows.values()];
}
