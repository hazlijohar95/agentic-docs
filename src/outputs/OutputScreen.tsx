import { Component, lazy, type ReactNode, type RefObject, Suspense, useCallback, useEffect, useImperativeHandle, useMemo, useRef, useState } from "react";
import { money } from "../lib/format.ts";
import { addressOf, download, KINDS, type OutputKind } from "../lib/kinds.ts";
import { publishSavedWorkbook, savedWorkbooks } from "../lib/publish.ts";
import type { SavedFile } from "../lib/saved.ts";
import { compareFigures, type Figure, type FigureChange, type Figures, type Rows, type Shown } from "../office/figures.ts";
import { saveLabel, useSaving } from "../useSaving.ts";
import { type EditorHandle, type EditorState, messageOf } from "./editor.ts";
import { Mark } from "../Mark.tsx";

const EDITORS = { document: lazy(() => import("./DocumentEditor.tsx")), slides: lazy(() => import("./SlidesEditor.tsx")) };
/** Reading and changing the linked figures in a file. */
const loadLinks = (kind: OutputKind) => (kind === "document" ? import("../office/document.ts") : import("../office/slides.ts"));

const UNTOUCHED: EditorState = { version: null, changed: false, canUndo: false, canRedo: false };

/** The workbook behind the linked figures, or null when it isn't in this browser. */
type Origin = { fileName: string; figures: Figures } | null;

/** The workbook that is open in the app, with its figures as they are now. */
export interface OpenWorkbook {
  id: string;
  fileName: string;
  figures: Figures;
}

/** Puts a figure of the workbook with this id where the person is working in the file. */
export type InsertFigure = (key: string, figure: Figure, workbook: string) => Promise<void>;

interface Props {
  kind: OutputKind;
  id: string;
  /** When it was last saved in this browser, or null. */
  savedAt: number | null;
  file: Uint8Array;
  fileName: string;
  /** The id of the workbook its figures come from. */
  source: string | null;
  onSource: (id: string) => void;
  open: OpenWorkbook | null;
  /** Whether the workbook is on the screen beside this file. */
  beside: boolean;
  /** Shows a workbook beside this file, or hides it for null. Null when there is no room for two. */
  onBeside: ((workbook: string | null) => void) | null;
  insertRef: RefObject<InsertFigure | null>;
  saveRef: RefObject<(() => Promise<boolean>) | null>;
  onSplit: (id: string) => void;
  /** Whether the account has every change. */
  inAccount: boolean;
}

/** A Word document or slides, with the figures it takes from a workbook. */
export function OutputScreen({ kind, id, savedAt, file, fileName, source, onSource, open, beside, onBeside, insertRef, saveRef, onSplit, inAccount }: Props) {
  const [initialSource] = useState(source);
  const [state, setState] = useState(UNTOUCHED);
  const [error, setError] = useState<string | null>(null);
  const [shown, setShown] = useState<Shown>([]);
  const [saved, setSaved] = useState<Origin | undefined>(undefined);
  const [workbooks, setWorkbooks] = useState<SavedFile[]>([]);
  const [busy, setBusy] = useState(false);
  const editor = useRef<EditorHandle>(null);
  /** The file as it was last saved. */
  const written = useRef(file);
  const { version, changed, canUndo, canRedo } = state;

  const readShown = useCallback(async (bytes: Uint8Array) => setShown((await loadLinks(kind)).readFigures(bytes)), [kind]);

  const { state: saveState, save } = useSaving({
    id,
    savedAt,
    // Unlike a workbook, a new one is kept from the start: it was made on purpose and is small.
    touched: savedAt === null || changed || source !== initialSource,
    version: useMemo(() => ({}), [version, source]),
    contents: async (id) => {
      const bytes = (await editor.current?.bytes()) ?? file;
      // Someone may have typed over a figure, or deleted it.
      await readShown(bytes);
      written.current = bytes;
      return { kind, id, fileName, file: new Blob([new Uint8Array(bytes)]), source };
    },
    onSplit,
  });
  useImperativeHandle(
    saveRef,
    () => async () => {
      // Asking for the file finishes what is being typed, and that change hasn't been seen here yet.
      const bytes = await editor.current?.bytes().catch(() => undefined);
      if (!bytes) return save();
      const { isSamePackage } = await import("../office/package.ts");
      return save(!isSamePackage(bytes, written.current));
    },
    [save],
  );

  useEffect(() => {
    readShown(file).catch((cause: unknown) => setError(messageOf(cause, "The file could not be read.")));
  }, [file, readShown]);

  // An open workbook is followed while it changes. Another one is read from where it was saved.
  const isOpen = !!open && open.id === source;
  const origin = isOpen ? open : saved;

  // The workbook may have changed in another tab, so it is read again whenever someone comes back to this one.
  const linked = shown.length > 0;
  useEffect(() => {
    let current = true;
    const read = async () => {
      const saved = await savedWorkbooks().catch(() => []);
      const found = linked && !isOpen && source && saved.some(({ id }) => id === source) ? await publishSavedWorkbook(source).catch(() => null) : null;
      if (!current) return;
      setWorkbooks(saved);
      setSaved(found && { fileName: found.fileName, figures: found.publication?.figures ?? {} });
    };
    void read();
    window.addEventListener("focus", read);
    return () => {
      current = false;
      window.removeEventListener("focus", read);
    };
  }, [linked, isOpen, source]);

  const changes = useMemo(() => (origin ? compareFigures(shown, origin.figures) : []), [origin, shown]);

  const replace = async (change: (bytes: Uint8Array, links: Awaited<ReturnType<typeof loadLinks>>) => Uint8Array) => {
    if (!editor.current) return;
    setBusy(true);
    setError(null);
    try {
      const next = change(await editor.current.bytes(), await loadLinks(kind));
      await editor.current.replace(next);
      await readShown(next);
    } catch (cause) {
      setError(messageOf(cause, "The figures could not be updated."));
    } finally {
      setBusy(false);
    }
  };

  useImperativeHandle(
    insertRef,
    () => async (key, figure, workbook) => {
      if (!editor.current) throw new Error("The file is still opening.");
      const next = await editor.current.insert(key, figure);
      onSource(workbook);
      await readShown(next);
    },
    [onSource, readShown],
  );

  const workbook = source ?? open?.id;
  const Editor = EDITORS[kind];
  return (
    <div className="workspace">
      <header>
        {!beside && (
          <a className="home-link" href="#" title="All jobs">
            <Mark /> Agentic Docs
          </a>
        )}
        <span className="workbook-name">{fileName}</span>
        <span className="save-state" role="status">
          {saveLabel(saveState, inAccount)}
        </span>
        {!onBeside && origin && source && (
          <a className="button" href={addressOf("workbook", source)}>
            Open workbook
          </a>
        )}
        {onBeside && !beside && workbook && (
          <button type="button" className="button" onClick={() => onBeside(workbook)}>
            Show workbook
          </button>
        )}
        {onBeside && !workbook && workbooks.length > 0 && (
          <WorkbookPicker label="Use numbers from" workbooks={workbooks} onPick={onBeside} />
        )}
        {onBeside && beside && workbook && (
          <>
            <button type="button" className="button" onClick={() => onBeside(null)}>
              Hide workbook
            </button>
            <a className="button" href={addressOf("workbook", workbook)}>
              Close
            </a>
          </>
        )}
        <button type="button" className="button" disabled={!canUndo} onClick={() => editor.current?.undo()}>
          Undo
        </button>
        <button type="button" className="button" disabled={!canRedo} onClick={() => editor.current?.redo()}>
          Redo
        </button>
        <button
          type="button"
          className="button"
          onClick={() =>
            void editor.current?.bytes().then(
              (bytes) => download(bytes, fileName, kind),
              (cause: unknown) => setError(messageOf(cause, "The file could not be downloaded.")),
            )
          }
        >
          Download
        </button>
      </header>
      {error && (
        <div className="notice notice-error" role="alert">
          {error}
          <button type="button" className="button" onClick={() => setError(null)}>
            Dismiss
          </button>
        </div>
      )}
      {saveState === "failed" && (
        <div className="notice notice-error" role="alert">
          This file could not be saved in the browser. Download it to keep your changes.
          <button type="button" className="button" onClick={() => void save()}>
            Try again
          </button>
        </div>
      )}
      {linked && origin === null && workbooks.length > 0 && (
        <div className="notice notice-check">
          <span>
            {shown.length} figures in this file come from a workbook{source ? " that is no longer in this browser" : ""}. Choose a workbook to compare them with.
          </span>
          <WorkbookPicker label="Choose a workbook" workbooks={workbooks} onPick={onSource} />
        </div>
      )}
      {origin && changes.length > 0 && (
        <FiguresNotice
          changes={changes}
          workbook={origin.fileName}
          busy={busy}
          onUpdate={() => void replace((bytes, links) => links.writeFigures(bytes, origin.figures))}
          onKeep={(key) => void replace((bytes, links) => links.unlinkFigure(bytes, key))}
        />
      )}
      <div className={`output output-${kind}`}>
        <Contained>
          <Suspense fallback={<p className="opening">Opening the {KINDS[kind].title.toLowerCase()}</p>}>
            <Editor file={file} handleRef={editor} onState={setState} onError={setError} />
          </Suspense>
        </Contained>
      </div>
    </div>
  );
}

function WorkbookPicker({ label, workbooks, onPick }: { label: string; workbooks: SavedFile[]; onPick: (id: string) => void }) {
  return (
    <select aria-label={label} value="" onChange={(event) => onPick(event.target.value)}>
      <option value="">{label}</option>
      {workbooks.map(({ id, fileName }) => (
        <option key={id} value={id}>
          {fileName}
        </option>
      ))}
    </select>
  );
}

/** Keeps a failure in an editor, such as one that can't be downloaded, from taking down the rest of the app. */
class Contained extends Component<{ children: ReactNode }, { failed: boolean }> {
  override state = { failed: false };

  static getDerivedStateFromError() {
    return { failed: true };
  }

  override render() {
    return this.state.failed ? <p className="opening">The editor stopped working. Reload the page to open the last saved version.</p> : this.props.children;
  }
}

interface FiguresNoticeProps {
  changes: FigureChange[];
  workbook: string;
  busy: boolean;
  onUpdate: () => void;
  onKeep: (key: string) => void;
}

/** Shows what an update would change before anything is changed. */
function FiguresNotice({ changes, workbook, busy, onUpdate, onKeep }: FiguresNoticeProps) {
  const updatable = changes.filter(({ before, after }) => before !== "" && after !== null).length;
  const count = changes.length === 1 ? "1 figure differs" : `${changes.length} figures differ`;
  return (
    <div className="notice notice-check notice-figures" role="status">
      <details>
        <summary>
          <strong>{count}</strong> from {workbook}
        </summary>
        <ul className="figure-changes">
          {changes.map(({ key, label, before, after }, index) => (
            <li key={index}>
              <strong>{label}</strong>
              <FigureDifference before={before} after={after} />
              <button type="button" className="button" disabled={busy} title="Keeps the text and stops following the workbook" onClick={() => onKeep(key)}>
                Keep mine
              </button>
            </li>
          ))}
        </ul>
      </details>
      {updatable > 0 && (
        <button type="button" className="button button-primary" disabled={busy} onClick={onUpdate}>
          {updatable === 1 ? "Update 1 figure" : `Update ${updatable} figures`}
        </button>
      )}
    </div>
  );
}

const MOST_ROWS = 4;

function FigureDifference({ before, after }: Pick<FigureChange, "before" | "after">) {
  if (after === null) return <span>The workbook has no value for this now, so it stays as it is.</span>;
  if (before === "") return <span>This was typed over or deleted. {typeof after === "string" ? `The workbook says ${after}, and an` : "An"} update leaves the document as it is.</span>;
  if (typeof before === "string" || typeof after === "string") {
    return (
      <span>
        <del>{String(before)}</del> <ins>{String(after)}</ins>
      </span>
    );
  }
  const text = (row: Rows[number] | undefined) => row?.filter((cell) => cell !== "").map((cell) => (typeof cell === "number" ? money(cell) : cell)).join(", ") ?? "";
  const rows = Array.from({ length: Math.max(before.length, after.length) }, (_, index) => [text(before[index]), text(after[index])] as const).filter(([a, b]) => a !== b);
  return (
    <span>
      {rows.slice(0, MOST_ROWS).map(([a, b], index) => (
        <span key={index} className="figure-row">
          {a && <del>{a}</del>} {b && <ins>{b}</ins>}
        </span>
      ))}
      {rows.length > MOST_ROWS && <span className="figure-row">and {rows.length - MOST_ROWS} more rows</span>}
    </span>
  );
}
