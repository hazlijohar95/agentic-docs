import type { CellRef, Problem, Report } from "../jobs/job.ts";
import type { OutputKind } from "../lib/kinds.ts";
import { distance, money, signed } from "../lib/format.ts";

interface Props {
  report: Report | null;
  problem: Problem | null;
  onSelect: (cell: CellRef) => void;
  onPublish: (kind: OutputKind) => void;
}

export function ReportView({ report, problem, onSelect, onPublish }: Props) {
  if (!report) return <p className="view-empty">The report appears once the figures are compared. Start with the suggestion on the right.</p>;
  if (problem) {
    return (
      <p className="view-empty">
        The report can't be shown yet. {problem.message}{" "}
        <button type="button" className="button" onClick={() => onSelect(problem.cell)}>
          Show the cell
        </button>
      </p>
    );
  }

  const { basis } = report;
  const lines = [...report.lines].sort((a, b) => a.variance - b.variance);
  const flagged = lines.filter((line) => line.flagged);
  const widest = Math.max(1, ...lines.map(({ variance }) => Math.abs(variance)));
  return (
    <article className="report">
      <header>
        <h2>{report.title}</h2>
        <p className="muted">
          {report.company}, {report.period}. Amounts in {report.currency}.
        </p>
        <div className="report-actions">
          <button type="button" className="button" onClick={() => onPublish("document")}>
            Write a memo
          </button>
          <button type="button" className="button" onClick={() => onPublish("slides")}>
            Make slides
          </button>
        </div>
      </header>
      <div className="figures">
        {report.totals.map((figure) => (
          <div key={figure.label} className="figure">
            <span>{figure.label}</span>
            <strong>{money(figure.actual)}</strong>
            <span>{distance(figure, basis)}</span>
          </div>
        ))}
      </div>

      <section>
        <div className="chart-head">
          <h3>Variance by account</h3>
          <ul className="legend">
            <li className="is-worse">Worse than {basis.than}</li>
            <li className="is-better">Better than {basis.than}</li>
          </ul>
        </div>
        <ul className="bars">
          {lines.map((line) => {
            const width = `${(Math.abs(line.variance) / widest) * 100}%`;
            const summary = `${line.label}: actual ${money(line.actual)}, ${basis.than} ${money(line.base)}, variance ${signed(line.variance)}`;
            return (
              <li key={line.cell.row}>
                <button type="button" className="bar-row" aria-label={summary} onClick={() => onSelect(line.cell)}>
                  <span className="bar-label">{line.label}</span>
                  <span className="bar-side is-worse">
                    {line.variance < 0 && (
                      <>
                        <span className="bar-value">{signed(line.variance)}</span>
                        <span className="bar" style={{ width }} />
                      </>
                    )}
                  </span>
                  <span className="bar-side is-better">
                    {line.variance > 0 && <span className="bar" style={{ width }} />}
                    {line.variance >= 0 && <span className="bar-value">{signed(line.variance)}</span>}
                  </span>
                  <span className="tip" aria-hidden="true">
                    <strong>{signed(line.variance)}</strong> Actual {money(line.actual)}, {basis.than} {money(line.base)}
                  </span>
                </button>
              </li>
            );
          })}
        </ul>
      </section>

      <section>
        <h3>Marked variances</h3>
        {flagged.length ? (
          <table>
            <thead>
              <tr>
                <th>Account</th>
                <th className="number">Actual</th>
                <th className="number">{basis.heading}</th>
                <th className="number">Variance</th>
                <th>Comment</th>
              </tr>
            </thead>
            <tbody>
              {flagged.map((line) => (
                <tr key={line.cell.row}>
                  <td>{line.label}</td>
                  <td className="number">{money(line.actual)}</td>
                  <td className="number">{money(line.base)}</td>
                  <td className="number">
                    <button type="button" className="link" title="Show in the sheet" onClick={() => onSelect(line.cell)}>
                      {signed(line.variance)}
                    </button>
                  </td>
                  <td>{line.comment || <span className="muted">No comment yet</span>}</td>
                </tr>
              ))}
            </tbody>
          </table>
        ) : (
          <p className="muted">No variance passes both limits.</p>
        )}
      </section>
    </article>
  );
}
