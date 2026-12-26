import { useEffect, useState } from "react";
import { jobs, plannedJobs } from "./jobs/index.ts";
import type { Job } from "./jobs/job.ts";
import { addressOf, KINDS, type OutputKind } from "./lib/kinds.ts";
import { accountOf, deleteFile, listFiles, onFilesChanged, type SavedFile } from "./lib/saved.ts";
import { Mark } from "./Mark.tsx";
import type { Account } from "./useAccount.ts";

const MOST_RECENT = 5;
const savedOn = new Intl.DateTimeFormat(undefined, { dateStyle: "medium", timeStyle: "short" });

interface Props {
  /** The workbook that is still open, if any. */
  open: { id: string; fileName: string } | null;
  account: Account;
  onAccount: () => void;
  onStart: (job: Job) => void;
  onSample: () => void;
  onBlank: () => void;
  onDocument: () => void;
  onBlankOutput: (kind: OutputKind) => void;
  onOpenFile: () => void;
}

export function Home({ open, account, onAccount, onStart, onSample, onBlank, onDocument, onBlankOutput, onOpenFile }: Props) {
  const [saved, setSaved] = useState<SavedFile[] | null>(null);
  const [showAll, setShowAll] = useState(false);
  // Without storage there is nothing to list. The workspace says so when a save fails.
  const refresh = () => listFiles().then(setSaved, () => setSaved([]));
  useEffect(() => {
    void refresh();
    // Files can arrive from another device while this page is open.
    return onFilesChanged(() => void refresh());
  }, []);

  const others = (saved ?? []).filter(({ id }) => id !== open?.id);
  const user = account.server?.user ?? null;
  const isNew = saved?.length === 0 && !open;
  const remove = async ({ id, fileName }: SavedFile) => {
    const owner = await accountOf(id).catch(() => null);
    const isOwn = !!user && (owner === null || owner === user.id);
    if (!window.confirm(`Delete ${fileName} from this browser${isOwn ? " and your account" : ""}? This can't be undone.${owner && !isOwn ? " A copy that is in an account stays there." : ""}`)) return;
    await deleteFile(id, user?.id ?? null).catch(() => undefined);
  };

  return (
    <div className="home">
      <div className="home-inner">
        <div className="home-top">
          <p className="brand">
            <Mark /> Agentic Docs
          </p>
          {account.server?.accounts && (
            <button type="button" className="button" onClick={onAccount}>
              {user ? user.email : "Sign in"}
            </button>
          )}
        </div>
        <h1>{isNew ? "Start with your spreadsheet" : "What are you working on?"}</h1>
        {isNew && (
          <div className="welcome">
            <p>Pick the numbers that matter, and get a memo or slides that stay linked to them.</p>
            <button type="button" className="dropzone" onClick={onOpenFile}>
              <strong>Drop an Excel file here</strong>
              <span>or choose one. {user ? "It is saved to your account." : "It stays in this browser."}</span>
            </button>
            <button type="button" className="link" onClick={onSample}>
              No file at hand? Try a sample
            </button>
            <h2>Or start with a job</h2>
          </div>
        )}
        {open && (
          <a className="continue" href={addressOf("workbook", open.id)}>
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
            <span className="card-note">Uses AI to read the file</span>
          </button>
        </div>

        <div className="starts">
          <button type="button" className="button" onClick={onOpenFile}>
            Open a file
          </button>
          <button type="button" className="button" onClick={onBlank}>
            Blank workbook
          </button>
          <button type="button" className="button" onClick={() => onBlankOutput("document")}>
            Blank document
          </button>
          <button type="button" className="button" onClick={() => onBlankOutput("slides")}>
            Blank slides
          </button>
        </div>

        {others.length > 0 && (
          <>
            <h2>{user ? "Your files" : "Saved in this browser"}</h2>
            <SyncNote account={account} onAccount={onAccount} files={saved ?? []} />
            <ul className="saved">
              {(showAll ? others : others.slice(0, MOST_RECENT)).map((file) => (
                <li key={file.id}>
                  <a href={addressOf(file.kind, file.id)}>{file.fileName}</a>
                  <span>{KINDS[file.kind].title}</span>
                  <span>{savedOn.format(file.savedAt)}</span>
                  <button type="button" className="button" aria-label={`Delete ${file.fileName}`} onClick={() => void remove(file)}>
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

/** Whether the files are in the account, or that they could be. */
function SyncNote({ account: { server, synced, problem, sync }, onAccount, files }: { account: Account; onAccount: () => void; files: SavedFile[] }) {
  if (!server?.accounts) return null;
  if (!server.user) {
    return (
      <p className="sync-note">
        <button type="button" className="link" onClick={onAccount}>
          Sign in
        </button>{" "}
        to open them on other computers too, and to keep them when this browser is cleared.
      </p>
    );
  }
  if (problem) {
    return (
      <p className="sync-note" role="status">
        Not synced. {problem}{" "}
        <button type="button" className="link" onClick={() => void sync()}>
          Try again
        </button>
      </p>
    );
  }
  if (!synced) return <p className="sync-note" role="status">Syncing</p>;
  const nameOf = (id: string) => files.find((file) => file.id === id)?.fileName ?? "A file in your account";
  return (
    <div className="sync-note" role="status">
      {synced.isComplete && <p>Saved to your account.</p>}
      {synced.refused.map(({ id, message }) => (
        <p key={id}>
          {nameOf(id)} isn't synced. {message}
        </p>
      ))}
      {synced.foreign > 0 && <p>{synced.foreign === 1 ? "1 file here belongs" : `${synced.foreign} files here belong`} to another account, so yours doesn't get {synced.foreign === 1 ? "it" : "them"}.</p>}
    </div>
  );
}
