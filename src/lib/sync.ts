import type { RemoteFile } from "../../shared/account.ts";
import { FileRefused, pack, unpack } from "./parcel.ts";
import { loadSavedAt, putMark, readSyncState, removeMark, replaceFile, type SavedFile, type SyncMark } from "./saved.ts";

/** The files in an account. */
export interface Remote {
  list: () => Promise<RemoteFile[]>;
  load: (id: string) => Promise<{ version: number; bytes: Uint8Array }>;
  /** Replaces version `base` and returns the new one, or null when the account has another version by now. Null deletes. */
  save: (id: string, base: number, bytes: Uint8Array<ArrayBuffer> | null) => Promise<number | null>;
}

export interface SyncResult {
  /** Files that are open here and have a newer version in the account. */
  newer: string[];
  /** Files that aren't in the account as they are here, with the reason. */
  refused: { id: string; message: string }[];
  /** How many files here belong to another account. */
  foreign: number;
  /** Whether the account has every change that was made here. There can still be newer ones in it. */
  isSent: boolean;
  /** Whether both now have the same. */
  isComplete: boolean;
}

/** Files can change while they are synced, and a conflict leaves a copy that still has to go to the account. */
const MOST_PASSES = 3;

/**
 * Makes the files here and in the account the same. Nothing is lost when both changed: the account's version keeps its
 * place, and the one from here stays beside it as a copy. A file that someone edited wins from its deletion elsewhere.
 */
export async function syncFiles(remote: Remote, user: string, isOpen: (id: string) => boolean): Promise<SyncResult> {
  for (let pass = 1; ; pass += 1) {
    const { again, ...result } = await syncOnce(remote, user, isOpen);
    if (!again || pass === MOST_PASSES) return result;
  }
}

async function syncOnce(remote: Remote, user: string, isOpen: (id: string) => boolean): Promise<SyncResult & { again: boolean }> {
  const { files, marks } = await readSyncState();
  const there = new Map((await remote.list()).map((file) => [file.id, file]));
  const result = { newer: [] as string[], refused: [] as SyncResult["refused"], foreign: 0, isSent: true, isComplete: true, again: false };
  for (const id of new Set([...files.keys(), ...marks.keys(), ...there.keys()])) {
    const mark = marks.get(id);
    if (mark && mark.user !== user) {
      if (files.has(id)) result.foreign += 1;
      continue;
    }
    const one: One = { id, user, savedAt: files.get(id) ?? null, mark, there: there.get(id), isOpen: isOpen(id) };
    try {
      const outcome = await syncOne(remote, one);
      if (outcome === "same") continue;
      if (outcome === "newer") result.newer.push(id);
      else result.again = true;
      result.isComplete = false;
      if (outcome === "again" || isUnsent(one)) result.isSent = false;
    } catch (cause) {
      if (!(cause instanceof FileRefused)) throw cause;
      result.refused.push({ id, message: cause.message });
      result.isComplete = false;
      if (isUnsent(one)) result.isSent = false;
    }
  }
  return result;
}

interface One {
  id: string;
  user: string;
  savedAt: number | null;
  mark: SyncMark | undefined;
  there: RemoteFile | undefined;
  isOpen: boolean;
}

/**
 * Whether the file has something that the account doesn't. It does as well when the account has an older version than
 * this browser knows, or none, because the server's database was put back from a backup.
 */
const isUnsent = ({ savedAt, mark, there }: One) => savedAt !== null && (savedAt !== mark?.savedAt || (there?.version ?? 0) < mark.version);

/** `again` when something changed in the meantime, so the next sync has to look once more. */
async function syncOne(remote: Remote, one: One): Promise<"same" | "newer" | "again"> {
  const { id, user, savedAt, mark, there, isOpen } = one;
  const changedHere = isUnsent(one);
  const changedThere = !!there && there.version !== (mark?.version ?? 0);

  const receive = async (copy?: SavedFile) => {
    const { version, bytes } = await remote.load(id);
    const file = await unpack(id, bytes);
    return (await replaceFile(id, savedAt, file, { id, user, version, savedAt: file.savedAt }, copy)) ? "same" : "again";
  };
  const send = async (base: number) => {
    const file = savedAt === null ? null : await loadSavedAt(id, savedAt);
    if (!file) return "again";
    const version = await remote.save(id, base, await pack(file));
    if (version === null) return "again";
    await putMark({ id, user, version, savedAt });
    return "same";
  };

  if (savedAt === null) {
    if (there && !there.deleted) {
      if (changedThere || !mark) return receive();
      if ((await remote.save(id, mark.version, null)) === null) return "again";
    }
    if (mark) await removeMark(id);
    return "same";
  }
  if (there?.deleted) {
    if (changedHere) return send(there.version);
    // Whoever has it open can still decide to go on with it.
    if (isOpen) return "same";
    return (await replaceFile(id, savedAt, null, null)) ? "same" : "again";
  }
  if (!changedThere) return changedHere ? send(there?.version ?? 0) : "same";
  if (isOpen) return "newer";
  if (!changedHere) return receive();

  const file = await loadSavedAt(id, savedAt);
  if (!file) return "again";
  const theirs = await remote.load(id);
  // The account can have it already, when the answer to an earlier save got lost.
  if (isSame(theirs.bytes, await pack(file))) {
    await putMark({ id, user, version: theirs.version, savedAt });
    return "same";
  }
  const kept = await receive({ ...file, id: crypto.randomUUID(), fileName: file.fileName.replace(/(\.\w+)?$/, " (other version)$1") });
  return kept === "same" ? "again" : kept;
}

const isSame = (a: Uint8Array, b: Uint8Array) => a.length === b.length && a.every((byte, index) => byte === b[index]);
