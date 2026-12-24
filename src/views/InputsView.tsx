import { useState } from "react";
import type { InputField } from "../jobs/job.ts";
import type { CellContent } from "../lib/workbook.ts";

interface Props {
  fields: { field: InputField; value: CellContent }[];
  onChange: (field: InputField, value: string | number) => void;
}

/** The workbook's input cells as a form. The cells stay the only place the values are kept. */
export function InputsView({ fields, onChange }: Props) {
  return (
    <form className="inputs" onSubmit={(event) => event.preventDefault()}>
      <h2>Inputs</h2>
      <p className="muted">These are cells in the workbook. Changing one updates every figure that uses it.</p>
      {fields.map(({ field, value }) => (
        // A new value from the sheet, or from undo, starts the field again with that value.
        <Field key={`${field.label} ${value}`} field={field} value={value} onChange={(next) => onChange(field, next)} />
      ))}
    </form>
  );
}

function Field({ field, value, onChange }: { field: InputField; value: CellContent; onChange: (value: string | number) => void }) {
  const shown = field.kind === "percent" && typeof value === "number" ? String(Number((value * 100).toFixed(4))) : String(value ?? "");
  const [text, setText] = useState(shown);
  const [error, setError] = useState<string | null>(null);

  const commit = () => {
    if (text === shown) return setError(null);
    if (field.kind === "text") return onChange(text);
    const number = Number(text.replaceAll(",", ""));
    if (!text.trim() || !Number.isFinite(number) || number < 0) return setError("Enter a number that is zero or more.");
    setError(null);
    onChange(field.kind === "percent" ? number / 100 : number);
  };

  return (
    <label className="field">
      <span>{field.label}</span>
      <span className="field-value">
        <input
          type="text"
          inputMode={field.kind === "text" ? "text" : "decimal"}
          value={text}
          aria-invalid={!!error}
          onChange={(event) => setText(event.target.value)}
          onBlur={commit}
          onKeyDown={(event) => event.key === "Enter" && commit()}
        />
        {field.kind === "percent" && "%"}
      </span>
      {(error ?? field.help) && <span className={error ? "field-error" : "muted"}>{error ?? field.help}</span>}
    </label>
  );
}
