import { useCallback, useEffect, useRef, useState } from "react";
import type { ServerInfo } from "../shared/account.ts";
import { forgetSettings } from "./ai/settings.ts";
import { accountFiles, deleteAccount, loadServerInfo, SignedOutError, signOut } from "./lib/account.ts";
import { forgetProfile } from "./lib/profile.ts";
import { clearAccount, forgetAccount, onFilesChanged } from "./lib/saved.ts";
import { syncFiles, type SyncResult } from "./lib/sync.ts";

/** Long enough for a few saves in a row to go together. */
const PAUSE = 2000;

export interface Account {
  /** Null until the server has answered. */
  server: ServerInfo | null;
  /** What came of the last sync, or null while there is none or a change is waiting. */
  synced: SyncResult | null;
  /** Why the last sync failed as a whole, or null. */
  problem: string | null;
  /** Asks the server again who is signed in. */
  refresh: () => Promise<void>;
  /** Syncs now, also the open file `release` when the account has a newer version of it. */
  sync: (release?: string) => Promise<SyncResult | null>;
  /** Ends the session and takes the files of the account out of this browser. */
  leave: () => Promise<void>;
  /** Deletes the account with everything in it. The files in this browser stay. */
  remove: () => Promise<void>;
}

/** Who is signed in, and keeps the files in this browser and in the account the same. */
export function useAccount(openIds: string[]): Account {
  const [server, setServer] = useState<ServerInfo | null>(null);
  const [synced, setSynced] = useState<SyncResult | null>(null);
  const [problem, setProblem] = useState<string | null>(null);
  const open = useRef(openIds);
  open.current = openIds;
  const user = server?.user?.id ?? null;

  // Without an answer the app works as it does without accounts.
  const refresh = useCallback(() => loadServerInfo().then(setServer, () => undefined), []);
  useEffect(() => void refresh(), [refresh]);

  const sync = useCallback(
    async (release?: string): Promise<SyncResult | null> => {
      if (!user) return null;
      try {
        // One tab at a time, or each would send the same change.
        const result = await navigator.locks.request("agentic-docs:sync", () => syncFiles(accountFiles, user, (id) => id !== release && open.current.includes(id)));
        setSynced(result);
        setProblem(null);
        return result;
      } catch (cause) {
        if (cause instanceof SignedOutError) setServer((current) => current && { ...current, user: null });
        setSynced(null);
        setProblem(cause instanceof Error ? cause.message : "Your files could not be synced.");
        return null;
      }
    },
    [user],
  );

  useEffect(() => {
    if (!user) return;
    let timer: ReturnType<typeof setTimeout> | undefined;
    const soon = () => {
      clearTimeout(timer);
      timer = setTimeout(() => void sync(), PAUSE);
    };
    const stop = onFilesChanged((by) => {
      if (by !== "app") return;
      setSynced(null);
      soon();
    });
    const back = () => document.visibilityState === "visible" && void sync();
    window.addEventListener("online", soon);
    document.addEventListener("visibilitychange", back);
    void sync();
    return () => {
      clearTimeout(timer);
      stop();
      window.removeEventListener("online", soon);
      document.removeEventListener("visibilitychange", back);
    };
  }, [user, sync]);

  const leave = async () => {
    if (!user) return;
    await signOut();
    await navigator.locks.request("agentic-docs:sync", () => clearAccount(user));
    // The next person at this computer shouldn't find these either.
    forgetSettings();
    forgetProfile();
  };
  const remove = async () => {
    if (!user) return;
    await deleteAccount();
    await navigator.locks.request("agentic-docs:sync", () => forgetAccount(user));
  };

  return { server, synced, problem, refresh, sync, leave, remove };
}
