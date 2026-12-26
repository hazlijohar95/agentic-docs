import { useMemo, useState } from "react";
import { type About, describeAbout, findAbout, type FoundFigure } from "./lib/find-figures.ts";
import type { OutputKind } from "./lib/kinds.ts";
import { addressOfCells, type Cells } from "./lib/named-figures.ts";
import { loadProfile, saveProfile } from "./lib/profile.ts";
import type { Workbook } from "./lib/workbook.ts";

interface Props {
  workbook: Workbook;
  found: FoundFigure[];
  busy: boolean;
  onSelect: (cells: Cells) => void;
  /** Names the figures and makes a file with them. */
  onStart: (kind: OutputKind, figures: FoundFigure[], about: string) => void;
}

const PARTS: { id: keyof About; label: string; example: string }[] = [
  { id: "company", label: "Company", example: "" },
  { id: "period", label: "Period", example: "Such as Q1 2026" },
  { id: "currency", label: "Currency", example: "Such as USD" },
];

/** From a workbook nobody prepared to a memo or slides: the numbers that stand out, and one question. */
export function StartPanel({ workbook, found, busy, onSelect, onStart }: Props) {
  const [picked, setPicked] = useState<Record<string, boolean>>({});
  const [typed, setTyped] = useState<Partial<About>>({});
  const about: About = useMemo(() => {
    const [here, before] = [findAbout(workbook), loadProfile()];
    return { company: here.company || before.company, period: here.period, currency: here.currency || before.currency };
  }, [workbook]);
  const shown = { ...about, ...typed };
  const figures = found.filter(({ key, isLikely }) => picked[key] ?? isLikely);

  const start = (kind: OutputKind) => {
    saveProfile(shown);
    onStart(kind, figures, describeAbout(shown));
  };

  return (
    <>
      <h2>What do you want to make?</h2>
      <p className="muted">These numbers stand out in this workbook. They stay linked to their cells, so the file can follow when they change.</p>
      <ul className="figure-list" aria-label="Numbers to use">
        {found.map(({ key, label, content, cells, isLikely }) => (
          <li key={key}>
            <label className="figure-pick">
              <input type="checkbox" checked={picked[key] ?? isLikely} onChange={(event) => setPicked({ ...picked, [key]: event.target.checked })} />
              <span>
                <strong>{label}</strong>
                <span>{Array.isArray(content) ? `Table with ${content.length} rows` : content}</span>
              </span>
            </label>
            <button type="button" className="link" title="Show in the sheet" onClick={() => onSelect(cells)}>
              {addressOfCells(cells)}
            </button>
          </li>
        ))}
      </ul>
      <fieldset className="about">
        <legend>Under the title</legend>
        {PARTS.map(({ id, label, example }) => (
          <label key={id}>
            <span>{label}</span>
            <input type="text" autoComplete="off" value={shown[id]} placeholder={example} onChange={(event) => setTyped({ ...typed, [id]: event.target.value })} />
          </label>
        ))}
      </fieldset>
      <div className="starts">
        <button type="button" className="button button-primary" disabled={busy || !figures.length} onClick={() => start("document")}>
          Write a memo
        </button>
        <button type="button" className="button" disabled={busy || !figures.length} onClick={() => start("slides")}>
          Make slides
        </button>
      </div>
      <h3>Or choose cells yourself</h3>
    </>
  );
}
