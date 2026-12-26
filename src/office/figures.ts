/** The first row holds the headings. */
export type Rows = (string | number)[][];

/** What a workbook says under one name. Text for a sentence, rows for a table or a chart. */
export interface Figure {
  /** What people call it. */
  label: string;
  content: string | Rows;
}

/**
 * The figures of a workbook by key. A key starts with `fig_` and has only letters, digits and underscores, at most 40
 * characters, because Word uses it as the name of a bookmark and Excel as the name of cells.
 */
export type Figures = Record<string, Figure>;

/** Words in a document or on a slide: typed, or taken from the workbook under a key. */
export type Text = string | { figure: string };

export const isKey = (name: string | null | undefined): name is string => !!name && /^fig_[\p{L}\p{N}_]{1,36}$/u.test(name);

/** Turns a label such as "Operating profit" into part of a key. */
export const slug = (label: string) => label.toLowerCase().replace(/[^a-z0-9]+/g, "_").replace(/^_|_$/g, "").slice(0, 24);

export function textOf(figures: Figures, text: Text): string {
  return typeof text === "string" ? text : String(contentOf(figures, text.figure));
}

export function rowsOf(figures: Figures, key: string): Rows {
  const content = contentOf(figures, key);
  if (typeof content === "string") throw new Error(`${key} is text, not a table.`);
  return content;
}

function contentOf(figures: Figures, key: string): string | Rows {
  const figure = figures[key];
  if (!figure) throw new Error(`The workbook has no figure called ${key}.`);
  return figure.content;
}

/** What a file says for each linked figure. A key can come up twice, because people copy paragraphs and slides. */
export type Shown = [key: string, content: string | Rows][];

export interface FigureChange {
  key: string;
  label: string;
  before: string | Rows;
  /** Null when the workbook no longer has this figure, so the file keeps what it says. */
  after: string | Rows | null;
}

/** Where a file says something else than its workbook, because the workbook moved on or someone typed over a figure. */
export function compareFigures(shown: Shown, figures: Figures): FigureChange[] {
  return shown.flatMap(([key, before]) => {
    const figure = figures[key];
    if (figure && same(before, figure.content)) return [];
    return [{ key, label: figure?.label ?? key.slice(4).replaceAll("_", " "), before, after: figure?.content ?? null }];
  });
}

const same = (a: string | Rows, b: string | Rows) => JSON.stringify(asText(a)) === JSON.stringify(asText(b));
const asText = (content: string | Rows) => (typeof content === "string" ? content : content.map((row) => row.map(String)));
