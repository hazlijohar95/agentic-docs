import type { ColumnKind } from "../shared/extraction.ts";
import { countStatuses, type ReviewCell, type ReviewColumn, type ReviewTable } from "./lib/review.ts";

const KIND_LABELS: Record<ColumnKind, string> = { text: "Text", number: "Number", date: "Date" };

interface Props {
  tables: ReviewTable[];
  active: number;
  selected: ReviewCell | null;
  destination: string;
  overwritten: number;
  onActivate: (index: number) => void;
  onColumnChange: (column: number, change: Partial<ReviewColumn>) => void;
  onSelect: (cell: ReviewCell) => void;
  onInsert: () => void;
  onClose: () => void;
}

/** The extracted tables, before anything is written to the sheet. */
export function ReviewPanel(props: Props) {
  const { tables, active, selected, destination, overwritten } = props;
  const table = tables[active]!;
  const counts = countStatuses(table);
  const hasColumns = table.columns.some((column) => column.included);

  return (
    <section className="review" aria-label="Extracted tables">
      <div className="review-bar">
        <div className="tabs">
          {tables.map((item, index) => (
            <button key={index} type="button" className="tab" aria-pressed={index === active} onClick={() => props.onActivate(index)}>
              {item.name || `Table ${index + 1}`}
            </button>
          ))}
        </div>
        <button type="button" className="button" onClick={props.onClose}>
          Close
        </button>
        <button type="button" className="button button-primary" disabled={!hasColumns} onClick={props.onInsert}>
          Insert at {destination}
        </button>
      </div>
      <p className="review-summary">
        {table.rows.length} {table.rows.length === 1 ? "row" : "rows"}
        {counts.matched > 0 && <span>{counts.matched} values match the document</span>}
        {counts.check > 0 && <span className="is-check">{counts.check} to check</span>}
        {counts.unread > 0 && <span>{counts.unread} from an image, not checked against text</span>}
        {overwritten > 0 && (
          <span className="is-check">
            Replaces {overwritten} filled {overwritten === 1 ? "cell" : "cells"}
          </span>
        )}
        {selected?.reason && (
          <span className="is-check">
            {selected.value}: {selected.reason}
          </span>
        )}
      </p>
      <div className="review-scroll">
        <table>
          <thead>
            <tr>
              {table.columns.map((column, index) => (
                <th key={index} className={column.included ? undefined : "is-excluded"}>
                  <div className="column-head">
                    <input
                      type="checkbox"
                      checked={column.included}
                      aria-label={`Include ${column.name}`}
                      onChange={(event) => props.onColumnChange(index, { included: event.target.checked })}
                    />
                    <input
                      type="text"
                      value={column.name}
                      aria-label={`Heading of column ${index + 1}`}
                      onChange={(event) => props.onColumnChange(index, { name: event.target.value })}
                    />
                  </div>
                  <span className="column-kind">{KIND_LABELS[column.kind]}</span>
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {table.rows.map((row, rowIndex) => (
              <tr key={rowIndex}>
                {row.map((cell, index) => {
                  const column = table.columns[index]!;
                  return (
                    <td key={index} className={column.included ? undefined : "is-excluded"}>
                      {cell && (
                        <button
                          type="button"
                          className={`cell cell-${column.kind} ${cell.status === "check" ? "is-flagged" : ""}`}
                          aria-pressed={cell === selected}
                          title={cell.reason ?? undefined}
                          onClick={() => props.onSelect(cell)}
                        >
                          {cell.value}
                        </button>
                      )}
                    </td>
                  );
                })}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </section>
  );
}
