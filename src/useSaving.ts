import { useCallback, useEffect, useRef, useState } from "react";
import { type FileToSave, saveFile } from "./lib/saved.ts";

const PAUSE = 1000;

export type SaveState = "untouched" | "saving" | "saved" | "failed";

/** `inAccount` tells whether the account has everything too. */
export const saveLabel = (state: SaveState, inAccount: boolean): string =>
  ({ untouched: "", saving: "Saving", saved: inAccount ? "Saved to your account" : "Saved in this browser", failed: "Not saved" })[state];

interface Options {
  id: string;
  /** When the file was last saved, or null if it never was. */
  savedAt: number | null;
  /** False until the person changes something, so that only looking at a file doesn't store it. */
  touched: boolean;
  /** A new value for every change that has to be saved. */
  version: unknown;
  /** Receives the id to save under. */
  contents: (id: string) => Promise<FileToSave>;
  /** Another tab changed the file, so this one now has its own id. */
  onSplit: (id: string) => void;
}

/**
 * Saves a file in this browser shortly after each change. `save` does it now and tells whether all is safe; with
 * `always` also when no change was seen. `keep` makes sure the file is stored and returns its id, or null if that failed.
 */
export function useSaving({ id, savedAt, touched, version, contents, onSplit }: Options): { state: SaveState; save: (always?: boolean) => Promise<boolean>; keep: () => Promise<string | null> } {
  const [state, setState] = useState<SaveState>(savedAt === null ? "untouched" : "saved");
  const stored = useRef({ id, savedAt });
  const pending = useRef(false);
  const queue = useRef(Promise.resolve(true));
  const latest = useRef({ contents, onSplit });
  latest.current = { contents, onSplit };

  const save = useCallback((always = false) => {
    if (always) pending.current = true;
    const write = async (): Promise<boolean> => {
      if (!pending.current) return true;
      pending.current = false;
      try {
        const saved = await saveFile(await latest.current.contents(stored.current.id), stored.current.savedAt);
        const split = saved.id !== stored.current.id;
        stored.current = saved;
        if (split) latest.current.onSplit(saved.id);
        // A change made meanwhile isn't in what was just saved.
        if (pending.current) return write();
        setState("saved");
        return true;
      } catch (cause) {
        console.error("The file could not be saved.", cause);
        pending.current = true;
        setState("failed");
        return false;
      }
    };
    queue.current = queue.current.then(write);
    return queue.current;
  }, []);

  useEffect(() => {
    if (!touched) return;
    pending.current = true;
    setState("saving");
    const timer = setTimeout(() => void save(), PAUSE);
    return () => clearTimeout(timer);
  }, [touched, version, save]);

  useEffect(() => {
    // Browsers ask before closing only while something is unsaved.
    const warn = (event: BeforeUnloadEvent) => {
      if (!pending.current) return;
      event.preventDefault();
      void save();
    };
    const hide = () => {
      if (document.visibilityState === "hidden") void save();
    };
    window.addEventListener("beforeunload", warn);
    document.addEventListener("visibilitychange", hide);
    return () => {
      window.removeEventListener("beforeunload", warn);
      document.removeEventListener("visibilitychange", hide);
    };
  }, [save]);

  const keep = useCallback(async () => ((await save(stored.current.savedAt === null)) ? stored.current.id : null), [save]);

  return { state, save, keep };
}
