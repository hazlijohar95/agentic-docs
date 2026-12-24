import { useCallback, useEffect, useRef, useState } from "react";
import { type SavedWorkbook, saveWorkbook } from "./lib/saved.ts";

const PAUSE = 1000;

export type SaveState = "untouched" | "saving" | "saved" | "failed";
type Contents = Omit<SavedWorkbook, "id" | "savedAt">;

interface Options {
  id: string;
  /** When the workbook was last saved, or null if it never was. */
  savedAt: number | null;
  /** False until the person changes something, so that only looking at a file doesn't store it. */
  touched: boolean;
  /** A new value for every change that has to be saved. */
  version: unknown;
  contents: () => Promise<Contents>;
  /** Another tab changed the workbook, so this one now has its own id. */
  onSplit: (id: string) => void;
}

/** Saves the workbook in this browser shortly after each change. `save` does it now and tells whether all is safe. */
export function useSaving({ id, savedAt, touched, version, contents, onSplit }: Options): { state: SaveState; save: () => Promise<boolean> } {
  const [state, setState] = useState<SaveState>(savedAt === null ? "untouched" : "saved");
  const stored = useRef({ id, savedAt });
  const pending = useRef(false);
  const queue = useRef(Promise.resolve(true));
  const latest = useRef({ contents, onSplit });
  latest.current = { contents, onSplit };

  const save = useCallback(() => {
    const write = async () => {
      if (!pending.current) return true;
      pending.current = false;
      try {
        const saved = await saveWorkbook({ ...(await latest.current.contents()), id: stored.current.id }, stored.current.savedAt);
        const split = saved.id !== stored.current.id;
        stored.current = saved;
        if (split) latest.current.onSplit(saved.id);
        // A change made meanwhile has its own save coming.
        if (!pending.current) setState("saved");
        return !pending.current;
      } catch (cause) {
        console.error("The workbook could not be saved.", cause);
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

  return { state, save };
}
