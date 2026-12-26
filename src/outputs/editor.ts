import type { RefObject } from "react";
import type { Figure } from "../office/figures.ts";

/** What the screen around an editor can ask of it, whether it edits a document or slides. */
export interface EditorHandle {
  /** The file as it is now. */
  bytes: () => Promise<Uint8Array>;
  /** Swaps in a changed file, as one step that can be undone. */
  replace: (file: Uint8Array) => Promise<void>;
  /** Puts a linked figure where the person is working, as one step that can be undone, and returns the new file. */
  insert: (key: string, figure: Figure) => Promise<Uint8Array>;
  undo: () => void;
  redo: () => void;
}

export interface EditorState {
  /** A new value for every change. */
  version: unknown;
  changed: boolean;
  canUndo: boolean;
  canRedo: boolean;
}

export interface EditorProps {
  file: Uint8Array;
  handleRef: RefObject<EditorHandle | null>;
  onState: (state: EditorState) => void;
  onError: (message: string) => void;
}

export const messageOf = (cause: unknown, fallback: string) => (cause instanceof Error ? cause.message : fallback);
