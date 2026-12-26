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
const MARKS = "synced";

/** What an account has of a file. When the file itself is gone, it was deleted here after that. */
export interface SyncMark {
  id: string;
  /** Whose account it is in. Nobody else's gets it. */
  user: string;
  version: number;
  /** The `savedAt` of what was sent or received, or null when the account doesn't have it yet. */
  savedAt: number | null;
}

type Listener = (by: "app" | "sync") => void;
const listeners = new Set<Listener>();

/** Tells about every file that is saved or deleted in this tab. Returns how to stop. */
export function onFilesChanged(listener: Listener): () => void {
  listeners.add(listener);
  return () => void listeners.delete(listener);
}
const announce = (by: "app" | "sync") => listeners.forEach((listener) => listener(by));

function result<T>(request: IDBRequest<T>): Promise<T> {
  return new Promise((resolve, reject) => {
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

let database: Promise<IDBDatabase> | null = null;

function openDatabase(): Promise<IDBDatabase> {
  database ??= new Promise<IDBDatabase>((resolve, reject) => {
    const request = indexedDB.open("agentic-docs", 2);
    request.onupgradeneeded = ({ oldVersion }) => {
      if (oldVersion < 1) request.result.createObjectStore(STORE, { keyPath: "id" });
      request.result.createObjectStore(MARKS, { keyPath: "id" });
    };
    request.onblocked = () => reject(new Error("Close the other tabs of this app and reload. They still use an older version of it."));
    request.onsuccess = () => {
      // A later version of the app in another tab has to wait for this one otherwise.
      request.result.onversionchange = () => {
        request.result.close();
        database = null;
      };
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

async function transact<T>(mode: IDBTransactionMode, work: (files: IDBObjectStore, marks: IDBObjectStore) => Promise<T>): Promise<T> {
  const transaction = (await openDatabase()).transaction([STORE, MARKS], mode);
  const finished = new Promise<void>((resolve, reject) => {
    transaction.oncomplete = () => resolve();
    // A full disk shows up here, after every request has succeeded.
    transaction.onabort = () => reject(transaction.error);
  });
  const [value] = await Promise.all([work(transaction.objectStore(STORE), transaction.objectStore(MARKS)), finished]);
  return value;
}

/**
 * Saves a file. `previous` is when this tab last saved or loaded it. If another tab has saved it since, both versions
 * are kept: this one gets a new id, which is returned.
 */
export async function saveFile(file: FileToSave, previous: number | null): Promise<Pick<Saved, "id" | "savedAt">> {
  const saved = await transact("readwrite", async (store) => {
    const stored: SavedFile | undefined = await result(store.get(file.id));
    const id = stored && stored.savedAt !== previous ? crypto.randomUUID() : file.id;
    const savedAt = Math.max(Date.now(), (stored?.savedAt ?? 0) + 1);
    await result(store.put({ ...file, id, savedAt } satisfies SavedFile));
    return { id, savedAt };
  });
  announce("app");
  return saved;
}

/** Files saved before there were other kinds don't say that they are workbooks. */
export const withKind = (stored: SavedFile): SavedFile => ({ ...stored, kind: stored.kind ?? "workbook" }) as SavedFile;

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

/** Whose account a file belongs to, or null when it is in none. */
export const accountOf = async (id: string): Promise<string | null> =>
  (await transact("readonly", (_, marks) => result<SyncMark | undefined>(marks.get(id))))?.user ?? null;

/** Deletes a file here. It goes from the account of `user` too, but never from the account of someone who isn't signed in. */
export async function deleteFile(id: string, user: string | null): Promise<void> {
  await transact("readwrite", async (store, marks) => {
    const mark = await result<SyncMark | undefined>(marks.get(id));
    // A mark without its file tells the next sync about the deletion.
    await Promise.all([result(store.delete(id)), mark && mark.user !== user && result(marks.delete(id))]);
  });
  announce("app");
}

// ---- For syncing with an account ----

/** Every file with when it was saved, and what an account has of them. */
export async function readSyncState(): Promise<{ files: Map<string, number>; marks: Map<string, SyncMark> }> {
  const [files, marks] = await transact("readonly", (store, marks) => Promise.all([result<SavedFile[]>(store.getAll()), result<SyncMark[]>(marks.getAll())]));
  return { files: new Map(files.map(({ id, savedAt }) => [id, savedAt])), marks: new Map(marks.map((mark) => [mark.id, mark])) };
}

/** The file as it was saved then, or null when it has changed since. */
export async function loadSavedAt(id: string, savedAt: number): Promise<SavedFile | null> {
  const stored: SavedFile | undefined = await transact("readonly", (store) => result(store.get(id)));
  return stored?.savedAt === savedAt ? withKind(stored) : null;
}

export const putMark = (mark: SyncMark): Promise<unknown> => transact("readwrite", (_, marks) => result(marks.put(mark)));
export const removeMark = (id: string): Promise<unknown> => transact("readwrite", (_, marks) => result(marks.delete(id)));

/**
 * Puts what an account has in place of the file here, or deletes the file for null, and keeps `copy` beside it. Does
 * nothing and returns false when the file isn't the one saved at `expected` any more.
 */
export async function replaceFile(id: string, expected: number | null, next: SavedFile | null, mark: SyncMark | null, copy?: SavedFile): Promise<boolean> {
  const done = await transact("readwrite", async (store, marks) => {
    const stored: SavedFile | undefined = await result(store.get(id));
    if ((stored?.savedAt ?? null) !== expected) return false;
    await Promise.all([
      next ? result(store.put(next)) : result(store.delete(id)),
      mark ? result(marks.put(mark)) : result(marks.delete(id)),
      copy && result(store.put(copy)),
    ]);
    return true;
  });
  if (done) announce("sync");
  return done;
}

/**
 * Takes the files of an account out of this browser. Those the account doesn't have in full stay. Every one keeps a mark
 * that says whose it is, also when it is gone: another tab can still have it open and save it again, and it must never
 * go to the account of the next person.
 */
export async function clearAccount(user: string): Promise<void> {
  await transact("readwrite", async (store, marks) => {
    const [files, known] = await Promise.all([result<SavedFile[]>(store.getAll()), result<SyncMark[]>(marks.getAll())]);
    const byId = new Map(known.map((mark) => [mark.id, mark]));
    const own = (id: string) => result(marks.put({ id, user, version: 0, savedAt: null } satisfies SyncMark));
    await Promise.all([
      ...files.map(async ({ id, savedAt }): Promise<unknown> => {
        const mark = byId.get(id);
        if (!mark) return own(id);
        return mark.user === user && mark.savedAt === savedAt ? Promise.all([result(store.delete(id)), own(id)]) : undefined;
      }),
      // Without its file a mark is a deletion the account hasn't heard of. This makes it one that never happened.
      ...known.filter((mark) => mark.user === user && !files.some(({ id }) => id === mark.id)).map(({ id }) => own(id)),
    ]);
  });
  announce("sync");
}

/** After an account was deleted: its files stay here and can go to another account. */
export const forgetAccount = (user: string): Promise<unknown> =>
  transact("readwrite", async (_, marks) => {
    const known = await result<SyncMark[]>(marks.getAll());
    await Promise.all(known.filter((mark) => mark.user === user).map(({ id }) => result(marks.delete(id))));
  });
