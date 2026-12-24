import type { CellRef, Check } from "../jobs/job.ts";

export function ChecksView({ checks, onSelect }: { checks: Check[]; onSelect: (cell: CellRef) => void }) {
  return (
    <section className="checks">
      <h2>Checks</h2>
      <p className="muted">Calculated from the workbook each time it changes.</p>
      <ul>
        {checks.map(({ title, passed, detail, cell }) => (
          <li key={title}>
            <span className={passed ? "check-state is-passed" : "check-state is-failed"}>{passed ? "Passed" : "To do"}</span>
            <span>
              <strong>{title}</strong>
              <span className="muted">{detail}</span>
            </span>
            {cell && (
              <button type="button" className="button" onClick={() => onSelect(cell)}>
                Show cell
              </button>
            )}
          </li>
        ))}
      </ul>
    </section>
  );
}
