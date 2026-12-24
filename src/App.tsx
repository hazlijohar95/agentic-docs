import { initWasm } from "@extend-ai/react-xlsx";
import { useEffect, useRef, useState } from "react";
import { Home } from "./Home.tsx";
import { jobs } from "./jobs/index.ts";
import type { Job } from "./jobs/job.ts";
import { readDocument, type SourceDocument } from "./lib/document.ts";
import { loadWorkbook } from "./lib/saved.ts";
import type { SourcedCells } from "./lib/sheet.ts";
import { applyEdit, type Difference, findDifferences } from "./lib/workbook.ts";
import { type Panel, Workspace } from "./Workspace.tsx";

const isWorkbook = (file: File) => /\.(xlsx|xlsm|xls)$/i.test(file.name);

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
  panel: Panel;
  documents: SourceDocument[];
  sourcedCells: SourcedCells;
}

const NEW = { savedAt: null, firstSheet: null, differences: [], documents: [], sourcedCells: new Map() };
const ADDRESS = "#workbook/";

/** Holds the open workbook and switches between it and the home page. Workbooks are saved in this browser, nowhere else. */
export function App() {
  const [project, setProject] = useState<Project | null>(null);
  const [incoming, setIncoming] = useState<File[]>([]);
  const [error, setError] = useState<string | null>(null);
  const [dropping, setDropping] = useState(false);
  const [hash, setHash] = useState(location.hash);
  const save = useRef<(() => Promise<boolean>) | null>(null);
  const picker = useRef<HTMLInputElement>(null);

  useEffect(() => {
    const follow = () => setHash(location.hash);
    window.addEventListener("hashchange", follow);
    return () => window.removeEventListener("hashchange", follow);
  }, []);

  const wanted = hash.startsWith(ADDRESS) ? hash.slice(ADDRESS.length) : null;
  const showWorkspace = !!project && project.id === wanted;

  const open = async (load: () => Promise<Omit<Project, "key">>): Promise<boolean> => {
    if (save.current && !(await save.current()) && !window.confirm("Open another workbook? The latest changes to this one could not be saved and will be lost.")) return false;
    setError(null);
    try {
      const next = await load();
      setIncoming([]);
      setProject((current) => ({ ...next, key: (current?.key ?? 0) + 1 }));
      location.hash = ADDRESS + next.id;
      return true;
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : "The workbook could not be opened.");
      return false;
    }
  };

  // Reloading, going back or following a link asks for a workbook by its address.
  useEffect(() => {
    if (!wanted || wanted === project?.id) return;
    void open(async () => {
      const { file, sheet, documents, sourcedCells, ...saved } = await loadWorkbook(wanted);
      const bytes = await file.arrayBuffer();
      const { job } = await inspectFile(bytes);
      const panel = documents.length ? "documents" : "assistant";
      return { ...saved, file: bytes, job, firstSheet: sheet, panel, documents: await Promise.all(documents.map(readDocument)), sourcedCells: new Map(sourcedCells) };
    }).then((opened) => {
      if (!opened) location.hash = "";
    });
    // Only the address asks for a workbook. Opening one another way sets the address afterwards.
  }, [wanted]);

  const split = (id: string) => {
    if (showWorkspace) {
      history.replaceState(null, "", ADDRESS + id);
      setHash(location.hash);
    }
    setProject((current) => current && { ...current, id });
    setError("Another tab changed this workbook too. Your version is now saved as a separate workbook.");
  };

  const startBlank = (panel: Panel) => open(async () => ({ ...NEW, id: crypto.randomUUID(), file: await fetchBlank(), fileName: "Untitled.xlsx", job: null, panel }));

  const startJob = (job: Job) =>
    open(async () => {
      const bytes = applyEdit(await initWasm(), new Uint8Array(await fetchBlank()), job.create);
      return { ...NEW, id: crypto.randomUUID(), file: toArrayBuffer(bytes), fileName: job.fileName, job, firstSheet: job.firstSheet, panel: "assistant" };
    });

  const openWorkbook = (source: File) =>
    open(async () => {
      const file = await source.arrayBuffer();
      return { ...NEW, id: crypto.randomUUID(), file, fileName: source.name, ...(await inspectFile(file)), panel: "assistant" };
    });

  const openFiles = async (files: File[]) => {
    const workbook = files.find(isWorkbook);
    const sources = files.filter((file) => !isWorkbook(file));
    if (workbook) {
      if (!(await openWorkbook(workbook))) return;
    } else if (sources.length && !project) {
      if (!(await startBlank("documents"))) return;
    } else if (sources.length && project) location.hash = ADDRESS + project.id;
    if (sources.length) setIncoming(sources);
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
        accept=".xlsx,.xlsm,.xls"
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
      <div className="screens">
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
            initialPanel={project.panel}
            initialDocuments={project.documents}
            initialSourcedCells={project.sourcedCells}
            incoming={incoming}
            visible={showWorkspace}
            onOpenWorkbook={() => picker.current?.click()}
            saveRef={save}
            onSplit={split}
          />
        )}
        {/* The workspace stays mounted underneath, so going home keeps undo history, documents and source links. */}
        {!showWorkspace && wanted && (
          <p className="opening" role="status">
            Opening the workbook
          </p>
        )}
        {!showWorkspace && !wanted && (
          <Home
            open={project}
            onStart={(job) => void startJob(job)}
            onBlank={() => void startBlank("assistant")}
            onDocument={() => void startBlank("documents")}
            onOpenWorkbook={() => picker.current?.click()}
          />
        )}
      </div>
      {dropping && <div className="drop-hint">Drop to open</div>}
    </div>
  );
}

async function fetchBlank(): Promise<ArrayBuffer> {
  const response = await fetch("/blank.xlsx");
  if (!response.ok) throw new Error("The empty workbook could not be loaded. Reload the page.");
  return response.arrayBuffer();
}

const toArrayBuffer = (bytes: Uint8Array): ArrayBuffer => new Uint8Array(bytes).buffer;

/** Learns what the app has to know about a file. For one the engine can't read, the spreadsheet shows its own error. */
async function inspectFile(file: ArrayBuffer): Promise<Pick<Project, "job" | "differences">> {
  const engine = await initWasm();
  try {
    const workbook = engine.Workbook.fromBytes(new Uint8Array(file));
    try {
      return { job: jobs.find((job) => job.recognizes(workbook)) ?? null, differences: findDifferences(workbook) };
    } finally {
      workbook.free();
    }
  } catch {
    return { job: null, differences: [] };
  }
}
