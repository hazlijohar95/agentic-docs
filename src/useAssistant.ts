import { useCallback, useEffect, useRef, useState } from "react";
import type { Conversation, Tools } from "./ai/assistant.ts";
import type { ModelSettings } from "./ai/settings.ts";

export interface Entry {
  from: "person" | "assistant" | "note";
  text: string;
}

export interface Assistant {
  entries: Entry[];
  /** The answer that is being written. */
  writing: string;
  isRunning: boolean;
  error: string | null;
  /** What is typed for the next question. */
  question: string;
  setQuestion: (question: string) => void;
  ask: (question: string) => void;
  stop: () => void;
  clear: () => void;
}

/** A conversation about the open workbook. `describe` gives its outline at the moment of asking. */
export function useAssistant(settings: ModelSettings, describe: () => string, tools: Tools): Assistant {
  const [entries, setEntries] = useState<Entry[]>([]);
  const [writing, setWriting] = useState("");
  const [isRunning, setRunning] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [question, setQuestion] = useState("");
  const conversation = useRef<Conversation>({ messages: [], pending: [] });
  const turn = useRef<AbortController | null>(null);
  // The workbook changes during a turn, and the tools have to see it as it is then.
  const latest = useRef({ describe, tools });
  useEffect(() => {
    latest.current = { describe, tools };
  });

  const stop = useCallback(() => turn.current?.abort(), []);
  const clear = useCallback(() => {
    turn.current?.abort();
    turn.current = null;
    conversation.current = { messages: [], pending: [] };
    setEntries([]);
    setWriting("");
    setRunning(false);
    setError(null);
  }, []);
  // Another model can't read the reasoning of the one before, so it gets a new conversation.
  useEffect(() => clear, [settings, clear]);

  const ask = async (text: string) => {
    const asked = text.trim();
    if (!asked || turn.current) return;
    const abort = new AbortController();
    turn.current = abort;
    const isCurrent = () => turn.current === abort;
    const add = (entry: Entry) => isCurrent() && setEntries((current) => [...current, entry]);
    const before = conversation.current;
    add({ from: "person", text: asked });
    setQuestion("");
    setError(null);
    setRunning(true);
    try {
      const [{ converse }, { connect }] = await Promise.all([import("./ai/assistant.ts"), import("./ai/connect.ts")]);
      const done = await converse(before, `<workbook>\n${latest.current.describe()}\n</workbook>\n\n${asked}`, {
        ask: connect(settings),
        signal: abort.signal,
        onText: (text) => isCurrent() && setWriting(text),
        onAnswer: (text) => {
          add({ from: "assistant", text });
          if (isCurrent()) setWriting("");
        },
        tools: {
          read: (cells) => latest.current.tools.read(cells),
          change: async (change) => {
            const outcome = await latest.current.tools.change(change);
            add({ from: "note", text: `${outcome.ends ? "Not applied" : "Applied"}: ${change.title}` });
            return outcome;
          },
        },
      });
      if (isCurrent()) conversation.current = done;
    } catch (cause) {
      if (!isCurrent()) return;
      const { TurnError } = await import("./ai/assistant.ts");
      if (cause instanceof TurnError) conversation.current = cause.conversation;
      if (!abort.signal.aborted) setError(cause instanceof Error ? cause.message : "The assistant stopped.");
      // Nothing came of the question, so it goes back where it can be sent again.
      if (conversation.current.messages.length === before.messages.length) {
        setEntries((current) => current.slice(0, -1));
        setQuestion((typed) => typed || asked);
      }
    } finally {
      if (isCurrent()) {
        turn.current = null;
        setWriting("");
        setRunning(false);
      }
    }
  };

  return { entries, writing, isRunning, error, question, setQuestion, ask: (text) => void ask(text), stop, clear };
}
