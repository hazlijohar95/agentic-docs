import { useEffect, useRef } from "react";
import type { ModelSettings } from "./ai/settings.ts";
import type { Check, Command } from "./jobs/job.ts";
import type { Operation } from "./jobs/operations.ts";
import type { CellChange } from "./lib/workbook.ts";
import { ModelForm } from "./ModelForm.tsx";
import type { Assistant } from "./useAssistant.ts";

const SHOWN_ROWS = 8;

/** A change that waits for a yes. */
export interface Proposal {
  title: string;
  detail: string | null;
  operations: Operation[];
  by: "person" | "program";
  /** The operations in words. */
  steps: string[];
  changes: CellChange[];
}

/** Whether applying does anything. A new format, sheet, row or name changes no cell's content. */
const doesSomething = ({ operations, changes }: Proposal) => changes.length > 0 || operations.some((operation) => operation.do !== "write" && operation.do !== "run_command");

interface Props {
  assistant: Assistant;
  settings: ModelSettings;
  /** Who gets the questions, or null when a model has to be chosen first. */
  recipient: string | null;
  hasServerModel: boolean;
  /** Whether the form to choose a model is open. */
  choosing: boolean;
  onChoosing: (choosing: boolean) => void;
  suggestions: Command[];
  failedChecks: Check[];
  proposal: Proposal | null;
  busy: boolean;
  onSettings: (settings: ModelSettings) => void;
  onPropose: (command: Command) => void;
  onApply: () => void;
  onCancel: () => void;
  onStop: () => void;
  onOpenChecks: () => void;
  onOpenDocuments: () => void;
  onSearch: () => void;
}

/** Suggests the next step, answers questions, and shows exactly what a change does before anything is written. */
export function AssistantPanel(props: Props) {
  const { assistant, settings, proposal, recipient, choosing, onChoosing } = props;
  const { entries, writing, isRunning, error } = assistant;
  const end = useRef<HTMLDivElement>(null);
  useEffect(() => {
    end.current?.scrollIntoView({ block: "nearest" });
  }, [entries, writing, proposal, error]);

  if (choosing) {
    return (
      <ModelForm
        settings={settings}
        hasServerModel={props.hasServerModel}
        onClose={() => onChoosing(false)}
        onSave={(next) => {
          props.onSettings(next);
          onChoosing(false);
        }}
      />
    );
  }
  const isEmpty = !entries.length && !error;
  return (
    <section className="assistant has-composer" aria-label="Assistant">
      <div className="assistant-scroll">
        {isEmpty && !proposal && <Suggestions {...props} />}
        {!isEmpty && (
          <button type="button" className="link" onClick={() => { props.onStop(); assistant.clear(); }}>
            New conversation
          </button>
        )}
        <div className="entries" role="log">
          {entries.map(({ from, text }, index) => (
            <p key={index} className={`entry is-${from}`}>
              {text}
            </p>
          ))}
        </div>
        {writing && <p className="entry is-assistant">{writing}</p>}
        {isRunning && !writing && !proposal && (
          <p className="extract-status" role="status">
            <span className="spinner" /> Working
          </p>
        )}
        {error && (
          <p className="field-error" role="alert">
            {error}
          </p>
        )}
        {proposal && <ProposalView proposal={proposal} busy={props.busy} onApply={props.onApply} onCancel={props.onCancel} />}
        <div ref={end} />
      </div>
      <form
        className="composer"
        onSubmit={(event) => {
          event.preventDefault();
          if (recipient) assistant.ask(assistant.question);
        }}
      >
        <textarea
          rows={3}
          value={assistant.question}
          aria-label="Ask about this workbook"
          placeholder="Ask about this workbook, or say what to change"
          onChange={(event) => assistant.setQuestion(event.target.value)}
          onKeyDown={(event) => {
            if (event.key !== "Enter" || event.shiftKey || event.nativeEvent.isComposing) return;
            event.preventDefault();
            if (recipient) assistant.ask(assistant.question);
          }}
        />
        <div className="composer-row">
          <p className="muted">
            {recipient ? `Your question and the cells it reads go to ${recipient}.` : "To ask, use your own AI key or a model on your computer."}{" "}
            <button type="button" className="link" disabled={isRunning} onClick={() => onChoosing(true)}>
              {recipient ? "Change model" : "Choose a model"}
            </button>
          </p>
          {isRunning ? (
            <button type="button" className="button" onClick={props.onStop}>
              Stop
            </button>
          ) : (
            <button type="submit" className="button button-primary" disabled={!recipient || !assistant.question.trim()}>
              Send
            </button>
          )}
        </div>
      </form>
    </section>
  );
}

function Suggestions({ suggestions, failedChecks, busy, ...props }: Props) {
  return (
    <>
      <h2>Next step</h2>
      {suggestions.map((command) => (
        <button key={command.id} type="button" className="card" disabled={busy} onClick={() => props.onPropose(command)}>
          <strong>{command.title}</strong>
          <span>{command.detail}</span>
        </button>
      ))}
      {!suggestions.length && failedChecks[0] && (
        <button type="button" className="card" onClick={props.onOpenChecks}>
          <strong>
            {failedChecks.length} {failedChecks.length === 1 ? "check needs" : "checks need"} attention
          </strong>
          <span>{failedChecks[0].detail}</span>
        </button>
      )}
      {!suggestions.length && !failedChecks.length && (
        <button type="button" className="card" onClick={props.onOpenDocuments}>
          <strong>Add figures from a document</strong>
          <span>Turn a PDF, scan or photo into rows in this workbook.</span>
        </button>
      )}
      <button type="button" className="link" onClick={props.onSearch}>
        See everything you can do
      </button>
    </>
  );
}

function ProposalView({ proposal, busy, onApply, onCancel }: { proposal: Proposal; busy: boolean; onApply: () => void; onCancel: () => void }) {
  const { title, detail, by, steps, changes } = proposal;
  const rows = groupByRow(changes);
  const sheets = [...new Set(changes.map(({ sheet }) => sheet))].join(", ");
  return (
    <section className="proposal" aria-label="Proposed change">
      <h2>{title}</h2>
      {detail && <p>{detail}</p>}
      {by === "program" && (
        <ol className="steps">
          {steps.map((step, index) => (
            <li key={index}>{step}</li>
          ))}
        </ol>
      )}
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
              <li key={`${cells[0]!.sheet} ${cells[0]!.row} ${cells[0]!.removed}`}>
                <span className="change-row">{cells[0]!.row + 1}</span>
                <span className="change-cells">
                  {cells.map(({ col, before, shown, removed }) => (
                    <span key={col}>
                      {before !== null && <del>{before}</del>} {shown || <em>{removed ? "deleted" : "empty"}</em>}
                    </span>
                  ))}
                </span>
              </li>
            ))}
          </ul>
          {rows.length > SHOWN_ROWS && <p className="muted">and {rows.length - SHOWN_ROWS} more rows</p>}
        </>
      ) : (
        <p>{doesSomething(proposal) ? "No cell shows something else afterwards. Nothing is written until you apply it." : "This would change nothing."}</p>
      )}
      <div className="actions">
        <button type="button" className="button button-primary" disabled={busy || !doesSomething(proposal)} onClick={onApply}>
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
    const key = `${change.sheet}\n${change.row}\n${change.removed}`;
    const row = rows.get(key);
    if (row) row.push(change);
    else rows.set(key, [change]);
  }
  return [...rows.values()];
}
