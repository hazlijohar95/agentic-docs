import { initWasm } from "@extend-ai/react-xlsx";
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { AccountBox } from "./AccountBox.tsx";
import { Home } from "./Home.tsx";
import { jobs } from "./jobs/index.ts";
import type { Job, Publication } from "./jobs/job.ts";
import { readDocument, type SourceDocument } from "./lib/document.ts";
import { addressOf, createOutput, type FileKind, fetchBlank, KINDS, kindOf, type OutputKind, parseAddress } from "./lib/kinds.ts";
import { findLoss } from "./lib/loss.ts";
import { createSample, SAMPLE_FILE } from "./lib/sample.ts";
import { loadOutput, loadWorkbook } from "./lib/saved.ts";
import type { SourcedCells } from "./lib/sheet.ts";
import { applyEdit, type Difference, findDifferences } from "./lib/workbook.ts";
import { type InsertFigure, type OpenWorkbook, OutputScreen } from "./outputs/OutputScreen.tsx";
import { useAccount } from "./useAccount.ts";
import { useWide } from "./useWide.ts";
import { type Panel, Workspace } from "./Workspace.tsx";

interface Project {
  /** Changes with every opened workbook. The id can change while one is open, when another tab saved it too. */
  key: number;
  id: string;
  savedAt: number | null;
  file: ArrayBuffer;
  fileName: string;
  job: Job | null;
  firstSheet: string | null;
  differences: Difference[];
  /** Kinds of content in the opened file that this app can't keep. */
  lost: string[];
  panel: Panel;
  documents: SourceDocument[];
  sourcedCells: SourcedCells;
}

/** The open document or slides. Leaving it closes it, because it is saved and opens again quickly. */
interface Output {
  key: number;
  kind: OutputKind;
  id: string;
  savedAt: number | null;
  file: Uint8Array;
  fileName: string;
  source: string | null;
}

const NEW = { savedAt: null, firstSheet: null, differences: [], lost: [], documents: [], sourcedCells: new Map() };

/** Holds the open files and switches between them and the home page. Files are saved in this browser, nowhere else. */
export function App() {
  const [project, setProject] = useState<Project | null>(null);
  const [output, setOutput] = useState<Output | null>(null);
  /** The open workbook with its figures as they are now. */
  const [live, setLive] = useState<OpenWorkbook | null>(null);
  /** Whether someone asked for the workbook beside the open file, or null to show it when the file takes its figures from it. */
  const [beside, setBeside] = useState<boolean | null>(null);
  const [incoming, setIncoming] = useState<File[]>([]);
  const [error, setError] = useState<string | null>(null);
  const [dropping, setDropping] = useState(false);
  const [hash, setHash] = useState(location.hash);
  const save = useRef<(() => Promise<boolean>) | null>(null);
  const saveOutput = useRef<(() => Promise<boolean>) | null>(null);
  const insert = useRef<InsertFigure | null>(null);
  const picker = useRef<HTMLInputElement>(null);
  const saveOpen = async () => (await Promise.all([save.current?.(), saveOutput.current?.()])).every((isSaved) => isSaved !== false);
  const account = useAccount([project?.id, output?.id].filter((id) => id !== undefined), saveOpen);
  const inAccount = !!account.server?.user && !!account.synced?.isComplete;
  const [askingAccount, setAskingAccount] = useState(false);

  useEffect(() => {
    // Both are saved before moving on: an open document closes, and it may compare its figures with the open workbook.
    let current = location.hash;
    const follow = async () => {
      if (location.hash === current) return;
      const [, outputSaved = true] = await Promise.all([save.current?.(), saveOutput.current?.()]);
      if (!outputSaved && !window.confirm("Leave this file? The latest changes could not be saved and will be lost.")) return history.back();
      current = location.hash;
      setHash(current);
      setOutput((output) => (output && addressOf(output.kind, output.id) === current ? output : null));
    };
    window.addEventListener("hashchange", follow);
    return () => window.removeEventListener("hashchange", follow);
  }, []);

  const wanted = useMemo(() => parseAddress(hash), [hash]);
  const showWorkspace = wanted?.kind === "workbook" && project?.id === wanted.id;
  const showOutput = !!output && wanted?.kind === output.kind && wanted.id === output.id;

  const wide = useWide();
  const source = output?.source ?? null;
  const showBoth = showOutput && wide && !!project && (source === project.id || (source === null && beside === true)) && beside !== false;

  /** Opens something and goes to its address, unless it opens beside what is on the screen. */
  const attempt = async (work: () => Promise<{ kind: FileKind; id: string } | null>): Promise<boolean> => {
    setError(null);
    try {
      const opened = await work();
      if (opened) location.hash = addressOf(opened.kind, opened.id);
      return true;
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : "The file could not be opened.");
      return false;
    }
  };

  const openOutput = (load: () => Promise<Omit<Output, "key">>) =>
    attempt(async () => {
      if (saveOutput.current && !(await saveOutput.current())) throw new Error("The open file could not be saved. Download it before opening another.");
      const next = await load();
      setBeside(null);
      setOutput((current) => ({ ...next, key: (current?.key ?? 0) + 1 }));
      return next;
    });

  const open = async (load: () => Promise<Omit<Project, "key">>, isBeside = false): Promise<boolean> => {
    if (save.current && !(await save.current()) && !window.confirm("Open another workbook? The latest changes to this one could not be saved and will be lost.")) return false;
    return attempt(async () => {
      const next = await load();
      setIncoming([]);
      setProject((current) => ({ ...next, key: (current?.key ?? 0) + 1 }));
      return isBeside ? null : { kind: "workbook", id: next.id };
    });
  };

  // Reloading, going back or following a link asks for a file by its address.
  useEffect(() => {
    if (!wanted || showWorkspace || showOutput) return;
    void (wanted.kind === "workbook" ? openSavedWorkbook(wanted.id) : openSavedOutput(wanted.id)).then((opened) => {
      if (!opened) location.hash = "";
    });
    // Only the address asks for a file. Opening one another way sets the address afterwards.
  }, [wanted]);

  const openSavedOutput = (id: string) =>
    openOutput(async () => {
      const { file, ...saved } = await loadOutput(id);
      return { ...saved, file: new Uint8Array(await file.arrayBuffer()) };
    });

  const showBeside = (id: string | null) => {
    setBeside(id !== null);
    if (id !== null && id !== project?.id) void openSavedWorkbook(id, true);
  };

  // A file opens together with its workbook, but never in place of another workbook that is open.
  useEffect(() => {
    if (showOutput && wide && source && !project) void openSavedWorkbook(source, true).then((opened) => opened || setError(null));
  }, [showOutput, wide, source]);

  const openSavedWorkbook = (id: string, isBeside = false) =>
    open(async () => {
      const { file, sheet, documents, sourcedCells, lost = [], ...saved } = await loadWorkbook(id);
      const bytes = await file.arrayBuffer();
      const { job } = await inspectFile(bytes);
      const panel = isBeside ? "figures" : documents.length ? "documents" : "assistant";
      return { ...saved, lost, file: bytes, job, firstSheet: sheet, panel, documents: await Promise.all(documents.map(readDocument)), sourcedCells: new Map(sourcedCells) };
    }, isBeside);

  const newer = [project && ({ kind: "workbook", ...project } as const), output].find((file) => file && account.synced?.newer.includes(file.id)) ?? null;
  /** Takes the account's version of an open file. If this one was changed too, it stays as a copy. */
  const openNewer = async ({ kind, id }: { kind: FileKind; id: string }) => {
    const isSaved = await (kind === "workbook" ? save : saveOutput).current?.();
    if (isSaved === false) return;
    await account.sync(id);
    if (kind !== "workbook") await openSavedOutput(id);
    else await openSavedWorkbook(id, !showWorkspace);
  };

  const split = (kind: FileKind, before: string, id: string) => {
    if (location.hash === addressOf(kind, before)) {
      history.replaceState(null, "", addressOf(kind, id));
      setHash(location.hash);
    }
    if (kind === "workbook") {
      setProject((current) => current && { ...current, id });
      // The file beside it keeps following the version on the screen.
      if (showBoth) setOutput((current) => current && current.source === before ? { ...current, source: id } : current);
    } else setOutput((current) => current && { ...current, id });
    setError("This file was changed somewhere else too. Your version is now saved as a separate file.");
  };

  const setSource = useCallback((source: string) => setOutput((current) => current && { ...current, source }), []);

  const newOutput = (kind: OutputKind, publication: Publication | null, source: string | null) =>
    openOutput(async () => ({ ...(await createOutput(kind, publication)), kind, id: crypto.randomUUID(), savedAt: null, source }));

  const startBlank = (panel: Panel) => open(async () => ({ ...NEW, id: crypto.randomUUID(), file: toArrayBuffer(await fetchBlank("workbook")), fileName: "Untitled.xlsx", job: null, panel }));

  const startJob = (job: Job) =>
    open(async () => {
      const bytes = applyEdit(await initWasm(), await fetchBlank("workbook"), job.create);
      return { ...NEW, id: crypto.randomUUID(), file: toArrayBuffer(bytes), fileName: job.fileName, job, firstSheet: job.firstSheet, panel: "assistant" };
    });

  const startSample = () =>
    open(async () => {
      const bytes = applyEdit(await initWasm(), await fetchBlank("workbook"), createSample);
      return { ...NEW, id: crypto.randomUUID(), file: toArrayBuffer(bytes), fileName: SAMPLE_FILE, job: null, panel: "figures" };
    });

  const openWorkbook = (source: File) =>
    open(async () => {
      const file = await source.arrayBuffer();
      const found = await inspectFile(file);
      return { ...NEW, id: crypto.randomUUID(), file, fileName: source.name, ...found, panel: found.job ? "assistant" : "figures" };
    });

  const openFiles = async (files: File[]) => {
    const workbook = files.find(({ name }) => kindOf(name) === "workbook");
    const written = files.find(({ name }) => kindOf(name) === "document" || kindOf(name) === "slides");
    const sources = files.filter(({ name }) => !kindOf(name));
    if (workbook) {
      if (!(await openWorkbook(workbook))) return;
    } else if (sources.length && !project) {
      if (!(await startBlank("documents"))) return;
    } else if (sources.length && project && !showBoth) location.hash = addressOf("workbook", project.id);
    if (sources.length) setIncoming(sources);
    const kind = written && kindOf(written.name);
    if (!written || !kind || kind === "workbook") return;
    await openOutput(async () => ({ kind, id: crypto.randomUUID(), savedAt: null, file: new Uint8Array(await written.arrayBuffer()), fileName: written.name, source: null }));
  };

  return (
    <div
      className="app"
      onDragOver={(event) => {
        if (!event.dataTransfer.types.includes("Files")) return;
        event.preventDefault();
        setDropping(true);
      }}
      onDragLeave={(event) => {
        if (!(event.relatedTarget instanceof Node) || !event.currentTarget.contains(event.relatedTarget)) setDropping(false);
      }}
      onDrop={(event) => {
        if (!event.dataTransfer.files.length) return;
        event.preventDefault();
        setDropping(false);
        void openFiles([...event.dataTransfer.files]);
      }}
    >
      <input
        ref={picker}
        type="file"
        hidden
        accept=".xlsx,.xlsm,.xls,.docx,.pptx"
        onChange={(event) => {
          void openFiles([...(event.target.files ?? [])]);
          event.target.value = "";
        }}
      />
      {error && (
        <div className="notice notice-error" role="alert">
          {error}
          <button type="button" className="button" onClick={() => setError(null)}>
            Dismiss
          </button>
        </div>
      )}
      {newer && (
        <div className="notice notice-check" role="status">
          <span>
            <strong>{newer.fileName} was changed on another device.</strong> If you changed it here too, your version stays as a copy.
          </span>
          <button type="button" className="button" onClick={() => void openNewer(newer)}>
            Open the new version
          </button>
        </div>
      )}
      <div className={showBoth ? "screens is-split" : "screens"}>
        {project && (
          <Workspace
            key={project.key}
            id={project.id}
            savedAt={project.savedAt}
            file={project.file}
            fileName={project.fileName}
            job={project.job}
            firstSheet={project.firstSheet}
            differences={project.differences}
            lost={project.lost}
            initialPanel={project.panel}
            initialDocuments={project.documents}
            initialSourcedCells={project.sourcedCells}
            incoming={incoming}
            visible={showWorkspace || showBoth}
            serverModel={account.server?.recipient ?? null}
            inAccount={inAccount}
            output={showBoth ? output.kind : null}
            onFigures={setLive}
            onInsert={async (key, figure, id) => {
              if (!insert.current) throw new Error("The file beside the workbook isn't open any more.");
              await insert.current(key, figure, id);
            }}
            onOpenFile={() => picker.current?.click()}
            onPublish={(kind, publication, id) => void newOutput(kind, publication, id)}
            saveRef={save}
            onSplit={(id) => split("workbook", project.id, id)}
          />
        )}
        {output && showOutput && (
          <div className="screen">
            <OutputScreen
              key={output.key}
              kind={output.kind}
              id={output.id}
              savedAt={output.savedAt}
              file={output.file}
              fileName={output.fileName}
              source={output.source}
              onSource={setSource}
              open={live && live.id === project?.id ? live : null}
              beside={showBoth}
              onBeside={wide ? showBeside : null}
              insertRef={insert}
              saveRef={saveOutput}
              inAccount={inAccount}
              onSplit={(id) => split(output.kind, output.id, id)}
            />
          </div>
        )}
        {/* The workspace stays mounted underneath, so going home keeps undo history, documents and source links. */}
        {wanted && !showWorkspace && !showOutput && (
          <p className="opening" role="status">
            Opening the {KINDS[wanted.kind].title.toLowerCase()}
          </p>
        )}
        {!wanted && (
          <Home
            open={project}
            account={account}
            onAccount={() => setAskingAccount(true)}
            onStart={(job) => void startJob(job)}
            onSample={() => void startSample()}
            onBlank={() => void startBlank("assistant")}
            onDocument={() => void startBlank("documents")}
            onBlankOutput={(kind) => void newOutput(kind, null, null)}
            onOpenFile={() => picker.current?.click()}
          />
        )}
      </div>
      {askingAccount && (
        <AccountBox
          account={account}
          onSaveOpen={saveOpen}
          onClose={() => setAskingAccount(false)}
        />
      )}
      {dropping && <div className="drop-hint">Drop to open</div>}
    </div>
  );
}

const toArrayBuffer = (bytes: Uint8Array): ArrayBuffer => new Uint8Array(bytes).buffer;

/** Learns what the app has to know about a file. For one the engine can't read, the spreadsheet shows its own error. */
async function inspectFile(file: ArrayBuffer): Promise<Pick<Project, "job" | "differences" | "lost">> {
  const engine = await initWasm();
  const bytes = new Uint8Array(file);
  try {
    const workbook = engine.Workbook.fromBytes(bytes);
    try {
      const lost = findLoss(bytes, () => workbook.saveXlsxBytes());
      return { job: jobs.find((job) => job.recognizes(workbook)) ?? null, differences: findDifferences(workbook), lost };
    } finally {
      workbook.free();
    }
  } catch {
    return { job: null, differences: [], lost: [] };
  }
}
