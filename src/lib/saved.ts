import type { StoredDocument } from "./document.ts";
import type { OutputKind } from "./kinds.ts";
import type { SourcedCell } from "./sheet.ts";
import type { Difference } from "./workbook.ts";

interface Saved {
  id: string;
  fileName: string;
  savedAt: number;
  file: Blob;
}

/** A workbook kept in this browser, with the documents its figures came from. */
export interface SavedWorkbook extends Saved {
  kind: "workbook";
  /** The sheet that was open. */
  sheet: string | null;
  documents: StoredDocument[];
  sourcedCells: [string, SourcedCell][];
  /** The warning about formulas that calculate differently, until it is dismissed. */
  differences: Difference[];
  /** The warning about content that was lost, until it is dismissed. Workbooks saved before it existed don't have it. */
  lost?: string[];
}

/** A Word document or slides kept in this browser. */
export interface SavedOutput extends Saved {
  kind: OutputKind;
  /** The id of the workbook its linked figures come from. */
  source: string | null;
}

export type SavedFile = SavedWorkbook | SavedOutput;
/** What has to be given to save a file. When it was saved is decided here. */
export type FileToSave = Omit<SavedWorkbook, "savedAt"> | Omit<SavedOutput, "savedAt">;

/** Holds every kind of file. The name is from when there were only workbooks. */
const STORE = "workbooks";

function result<T>(request: IDBRequest<T>): Promise<T> {
  return new Promise((resolve, reject) => {
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

let database: Promise<IDBDatabase> | null = null;

function openDatabase(): Promise<IDBDatabase> {
  database ??= new Promise<IDBDatabase>((resolve, reject) => {
    const request = indexedDB.open("agentic-docs", 1);
    request.onupgradeneeded = () => request.result.createObjectStore(STORE, { keyPath: "id" });
    request.onsuccess = () => {
      // The browser can close it, for example when the person clears site data. The next call opens it again.
      request.result.onclose = () => (database = null);
      resolve(request.result);
    };
    request.onerror = () => reject(request.error);
  }).catch((cause: unknown) => {
    database = null;
    throw cause;
  });
  return database;
}

async function transact<T>(mode: IDBTransactionMode, work: (store: IDBObjectStore) => Promise<T>): Promise<T> {
  const transaction = (await openDatabase()).transaction(STORE, mode);
  const finished = new Promise<void>((resolve, reject) => {
    transaction.oncomplete = () => resolve();
    // A full disk shows up here, after every request has succeeded.
    transaction.onabort = () => reject(transaction.error);
  });
  const [value] = await Promise.all([work(transaction.objectStore(STORE)), finished]);
  return value;
}

/**
 * Saves a file. `previous` is when this tab last saved or loaded it. If another tab has saved it since, both versions
 * are kept: this one gets a new id, which is returned.
 */
export function saveFile(file: FileToSave, previous: number | null): Promise<Pick<Saved, "id" | "savedAt">> {
  return transact("readwrite", async (store) => {
    const stored: SavedFile | undefined = await result(store.get(file.id));
    const id = stored && stored.savedAt !== previous ? crypto.randomUUID() : file.id;
    const savedAt = Math.max(Date.now(), (stored?.savedAt ?? 0) + 1);
    await result(store.put({ ...file, id, savedAt } satisfies SavedFile));
    return { id, savedAt };
  });
}

/** Files saved before there were other kinds don't say that they are workbooks. */
const withKind = (stored: SavedFile): SavedFile => ({ ...stored, kind: stored.kind ?? "workbook" }) as SavedFile;

async function loadFile(id: string): Promise<SavedFile> {
  const stored: SavedFile | undefined = await transact("readonly", (store) => result(store.get(id)));
  if (!stored) throw new Error("That file isn't saved in this browser.");
  return withKind(stored);
}

export async function loadWorkbook(id: string): Promise<SavedWorkbook> {
  const file = await loadFile(id);
  if (file.kind !== "workbook") throw new Error("That file isn't a workbook.");
  return file;
}

export async function loadOutput(id: string): Promise<SavedOutput> {
  const file = await loadFile(id);
  if (file.kind === "workbook") throw new Error("That file is a workbook.");
  return file;
}

/** Every saved file, the latest first. */
export async function listFiles(): Promise<SavedFile[]> {
  const stored: SavedFile[] = await transact("readonly", (store) => result(store.getAll()));
  return stored.map(withKind).sort((a, b) => b.savedAt - a.savedAt);
}

export const deleteFile = (id: string): Promise<undefined> => transact("readwrite", (store) => result(store.delete(id)));
