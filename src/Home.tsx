import { useEffect, useState } from "react";
import { jobs, plannedJobs } from "./jobs/index.ts";
import type { Job } from "./jobs/job.ts";
import { deleteWorkbook, listWorkbooks, type SavedWorkbook } from "./lib/saved.ts";

const MOST_RECENT = 5;
const savedOn = new Intl.DateTimeFormat(undefined, { dateStyle: "medium", timeStyle: "short" });

interface Props {
  /** The workbook that is still open, if any. */
  open: { id: string; fileName: string } | null;
  onStart: (job: Job) => void;
  onBlank: () => void;
  onDocument: () => void;
  onOpenWorkbook: () => void;
}

export function Home({ open, onStart, onBlank, onDocument, onOpenWorkbook }: Props) {
  const [saved, setSaved] = useState<SavedWorkbook[]>([]);
  const [showAll, setShowAll] = useState(false);
  // Without storage there is nothing to list. The workspace says so when a save fails.
  const refresh = () => listWorkbooks().then(setSaved, () => setSaved([]));
  useEffect(() => void refresh(), []);

  const others = saved.filter(({ id }) => id !== open?.id);
  const remove = async ({ id, fileName }: SavedWorkbook) => {
    if (!window.confirm(`Delete ${fileName} from this browser? This can't be undone.`)) return;
    await deleteWorkbook(id).catch(() => undefined);
    await refresh();
  };

  return (
    <div className="home">
      <div className="home-inner">
        <p className="brand">Agentic Docs</p>
        <h1>What are you working on?</h1>
        {open && (
          <a className="continue" href={`#workbook/${open.id}`}>
            <span>Continue</span>
            <strong>{open.fileName}</strong>
          </a>
        )}
        <div className="cards">
          {jobs.map((job) => (
            <button key={job.id} type="button" className="card" onClick={() => onStart(job)}>
              <strong>{job.title}</strong>
              <span>{job.detail}</span>
              <span className="card-note">Opens with sample figures</span>
            </button>
          ))}
          <button type="button" className="card" onClick={onDocument}>
            <strong>Tables from a document</strong>
            <span>Turn a PDF, scan or photo into rows, each linked to its source.</span>
            <span className="card-note">Uses Claude to read the file</span>
          </button>
        </div>

        {others.length > 0 && (
          <>
            <h2>Saved in this browser</h2>
            <ul className="saved">
              {(showAll ? others : others.slice(0, MOST_RECENT)).map((workbook) => (
                <li key={workbook.id}>
                  <a href={`#workbook/${workbook.id}`}>{workbook.fileName}</a>
                  <span>{savedOn.format(workbook.savedAt)}</span>
                  <button type="button" className="button" aria-label={`Delete ${workbook.fileName}`} onClick={() => void remove(workbook)}>
                    Delete
                  </button>
                </li>
              ))}
            </ul>
            {!showAll && others.length > MOST_RECENT && (
              <button type="button" className="link" onClick={() => setShowAll(true)}>
                Show all {others.length}
              </button>
            )}
          </>
        )}

        <h2>Start from a file</h2>
        <div className="starts">
          <button type="button" className="button" onClick={onOpenWorkbook}>
            Open a workbook
          </button>
          <button type="button" className="button" onClick={onBlank}>
            Blank workbook
          </button>
          <button type="button" className="button" disabled>
            Document (planned)
          </button>
          <button type="button" className="button" disabled>
            Slides (planned)
          </button>
        </div>

        <h2>Planned</h2>
        <ul className="planned">
          {plannedJobs.map(({ title, detail }) => (
            <li key={title}>
              <strong>{title}</strong>
              <span>{detail}</span>
            </li>
          ))}
        </ul>
      </div>
    </div>
  );
}
