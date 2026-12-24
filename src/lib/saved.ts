import type { StoredDocument } from "./document.ts";
import type { SourcedCell } from "./sheet.ts";
import type { Difference } from "./workbook.ts";

/** A workbook kept in this browser, with the documents its figures came from. */
export interface SavedWorkbook {
  id: string;
  fileName: string;
  savedAt: number;
  file: Blob;
  /** The sheet that was open. */
  sheet: string | null;
  documents: StoredDocument[];
  sourcedCells: [string, SourcedCell][];
  /** The warning about formulas that calculate differently, until it is dismissed. */
  differences: Difference[];
}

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
 * Saves a workbook. `previous` is when this tab last saved or loaded it. If another tab has saved it since, both
 * versions are kept: this one gets a new id, which is returned.
 */
export function saveWorkbook(workbook: Omit<SavedWorkbook, "savedAt">, previous: number | null): Promise<Pick<SavedWorkbook, "id" | "savedAt">> {
  return transact("readwrite", async (store) => {
    const stored: SavedWorkbook | undefined = await result(store.get(workbook.id));
    const id = stored && stored.savedAt !== previous ? crypto.randomUUID() : workbook.id;
    const savedAt = Math.max(Date.now(), (stored?.savedAt ?? 0) + 1);
    await result(store.put({ ...workbook, id, savedAt } satisfies SavedWorkbook));
    return { id, savedAt };
  });
}

export async function loadWorkbook(id: string): Promise<SavedWorkbook> {
  const stored: SavedWorkbook | undefined = await transact("readonly", (store) => result(store.get(id)));
  if (!stored) throw new Error("That workbook isn't saved in this browser.");
  return stored;
}

/** Every saved workbook, the latest first. */
export async function listWorkbooks(): Promise<SavedWorkbook[]> {
  const stored: SavedWorkbook[] = await transact("readonly", (store) => result(store.getAll()));
  return stored.sort((a, b) => b.savedAt - a.savedAt);
}

export const deleteWorkbook = (id: string): Promise<undefined> => transact("readwrite", (store) => result(store.delete(id)));
