import { useEffect, useRef, useState } from "react";
import { type Searchable, search } from "./lib/search.ts";

export interface Action extends Searchable {
  id: string;
  detail: string;
  /** The reason it can't run now, or null. */
  blocked: string | null;
  run: () => void;
}

interface Props {
  actions: Action[];
  /** Sends what was typed to the assistant. */
  onAsk: (question: string) => void;
  /** The reason it can't be sent now, or null. */
  askBlocked: string | null;
  onClose: () => void;
}

/** One box to find every feature by name or by describing it, or to ask the assistant. */
export function AskBox({ actions, onAsk, askBlocked, onClose }: Props) {
  const dialog = useRef<HTMLDialogElement>(null);
  const [query, setQuery] = useState("");
  const [position, setPosition] = useState(0);
  // What can run comes first, so that Enter always does something when it can.
  const found = search(actions, query).sort((a, b) => Number(!!a.blocked) - Number(!!b.blocked));
  if (query.trim()) found.push({ id: "ask-assistant", title: "Ask the assistant", detail: query.trim(), words: [], blocked: askBlocked, run: () => onAsk(query) });
  const active = found[Math.min(position, found.length - 1)];

  useEffect(() => dialog.current?.showModal(), []);
  useEffect(() => {
    if (active) document.getElementById(`ask-${active.id}`)?.scrollIntoView({ block: "nearest" });
  }, [active]);

  const run = (action: Action | undefined) => {
    if (!action || action.blocked) return;
    onClose();
    action.run();
  };

  return (
    <dialog ref={dialog} className="ask" aria-label="Ask or search" onClose={onClose} onClick={(event) => event.target === event.currentTarget && onClose()}>
      <input
        type="text"
        role="combobox"
        aria-expanded="true"
        aria-controls="ask-results"
        aria-activedescendant={active && `ask-${active.id}`}
        aria-label="What do you want to do?"
        placeholder="What do you want to do?"
        value={query}
        autoFocus
        onChange={(event) => {
          setQuery(event.target.value);
          setPosition(0);
        }}
        onKeyDown={(event) => {
          if (event.key === "Enter") run(active);
          const step = event.key === "ArrowDown" ? 1 : event.key === "ArrowUp" ? -1 : 0;
          if (!step || !found.length) return;
          event.preventDefault();
          setPosition((Math.min(position, found.length - 1) + step + found.length) % found.length);
        }}
      />
      <ul id="ask-results" role="listbox" aria-label="Results">
        {found.map((action, index) => (
          <li
            key={action.id}
            id={`ask-${action.id}`}
            role="option"
            aria-selected={action === active}
            aria-disabled={!!action.blocked}
            onPointerMove={() => setPosition(index)}
            onClick={() => run(action)}
          >
            <strong>{action.title}</strong>
            <span>{action.blocked ?? action.detail}</span>
          </li>
        ))}
      </ul>
    </dialog>
  );
}
