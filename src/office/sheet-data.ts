import { address } from "../lib/workbook.ts";
import { escape } from "./package.ts";

/** A cell of a sheet as the file has it. `attributes` leaves out the address, and `body` is the XML inside. */
export interface FileCell {
  col: number;
  attributes: string;
  body: string;
}

export interface FileRow {
  row: number;
  attributes: string;
  cells: FileCell[];
}

export interface SheetData {
  /** The namespace prefix the file uses, such as `x:`. Excel uses none. */
  prefix: string;
  rows: FileRow[];
}

const VALUE = String.raw`\s*=\s*(?:"([^"]*)"|'([^']*)')`;
const ATTRIBUTE = { r: attributePattern("r"), t: attributePattern("t"), s: attributePattern("s"), cm: attributePattern("cm"), ref: attributePattern("ref"), si: attributePattern("si"), r1: attributePattern("r1"), r2: attributePattern("r2") };
function attributePattern(name: string): RegExp {
  return new RegExp(String.raw`(?:^|\s)${name}${VALUE}`);
}

export function readAttribute(attributes: string, name: keyof typeof ATTRIBUTE): string | null {
  const match = ATTRIBUTE[name].exec(attributes);
  return match && (match[1] ?? match[2] ?? null);
}
export const dropAttributes = (attributes: string, ...names: string[]): string =>
  attributes.replace(/\s*([\w:.-]+)\s*=\s*(?:"[^"]*"|'[^']*')/g, (attribute, name: string) => (names.includes(name) ? "" : attribute));

/**
 * Splits a sheet's XML into its cells and the rest, in which an empty element holds their place. A large sheet has
 * millions of elements here, and a document tree of them takes too much time and memory.
 */
export function splitSheet(xml: string): { data: SheetData; rest: string } {
  const open = /<((?:[\w.-]+:)?)sheetData\s*(\/?)>/.exec(xml);
  if (!open) throw new Error("The sheet has no cells.");
  const prefix = open[1] ?? "";
  const start = open.index + open[0].length;
  const end = open[2] ? start : xml.lastIndexOf(`</${prefix}sheetData`);
  if (end < start) throw new Error("The sheet has damaged content.");
  const after = open[2] ? start : xml.indexOf(">", end) + 1;
  return { data: { prefix, rows: readRows(xml.slice(start, end), prefix) }, rest: `${xml.slice(0, open.index)}<${prefix}sheetData/>${xml.slice(after)}` };
}

function readRows(xml: string, prefix: string): FileRow[] {
  const tag = new RegExp(String.raw`<!\[CDATA\[[^]*?\]\]>|<!--[^]*?-->|<(/?)${prefix.replaceAll(".", "\\.")}(row|c)(?=[\s/>])((?:[^>"'/]|"[^"]*"|'[^']*')*)(/?)>`, "g");
  const rows: FileRow[] = [];
  let row: FileRow | null = null;
  let cell: FileCell | null = null;
  let bodyStart = 0;
  for (let match = tag.exec(xml); match; match = tag.exec(xml)) {
    const [, closing, name, attributes = "", empty] = match;
    if (name === "row" && !closing) {
      // The address can be left out, and then it is the next one.
      const at = readAttribute(attributes, "r");
      row = { row: at ? Number(at) - 1 : (rows.at(-1)?.row ?? -1) + 1, attributes: dropAttributes(attributes, "r", "spans"), cells: [] };
      rows.push(row);
    } else if (name === "c" && !closing && row) {
      const letters = readAttribute(attributes, "r")?.replace(/\d+$/, "");
      cell = { col: letters ? columnOf(letters) : (row.cells.at(-1)?.col ?? -1) + 1, attributes: attributes.replace(R, ""), body: "" };
      row.cells.push(cell);
      bodyStart = tag.lastIndex;
      if (empty) cell = null;
    } else if (name === "c" && closing && cell) {
      cell.body = xml.slice(bodyStart, match.index);
      cell = null;
    }
  }
  return rows;
}

const R = /\s*(?<![\w:.-])r\s*=\s*(?:"[^"]*"|'[^']*')/;

function columnOf(letters: string): number {
  let col = 0;
  for (let index = 0; index < letters.length; index += 1) col = col * 26 + (letters.charCodeAt(index) & 31);
  return col - 1;
}

/** Puts the cells back in the rest of the sheet. */
export function joinSheet({ prefix, rows }: SheetData, rest: string): string {
  const letters: string[] = [];
  const lettersOf = (col: number) => (letters[col] ??= address(0, col).slice(0, -1));
  const xml = rows.map(({ row, attributes, cells }) => {
    const content = cells.map(({ col, attributes, body }) => `<${prefix}c r="${lettersOf(col)}${row + 1}"${spaced(attributes)}${body ? `>${body}</${prefix}c>` : "/>"}`).join("");
    return `<${prefix}row r="${row + 1}"${spaced(attributes)}${content ? `>${content}</${prefix}row>` : "/>"}`;
  });
  return rest.replace(/<((?:[\w.-]+:)?)sheetData\s*\/>/, () => `<${prefix}sheetData>${xml.join("")}</${prefix}sheetData>`);
}

const spaced = (attributes: string) => (attributes.trim() ? ` ${attributes.trim()}` : "");

/** The formula of a cell, with the attributes of its element, or null. */
export function readFormula({ body }: FileCell): { attributes: string; text: string } | null {
  if (!body.includes("f")) return null;
  const match = /<((?:[\w.-]+:)?)f(?=[\s/>])((?:[^>"'/]|"[^"]*"|'[^']*')*)(?:\/>|>([^]*?)<\/\1f\s*>)/.exec(body);
  return match && { attributes: match[2] ?? "", text: unescape(match[3] ?? "") };
}

export function writeFormula(cell: FileCell, prefix: string, attributes: string, text: string): void {
  const formula = `<${prefix}f${spaced(attributes)}${text ? `>${escape(text)}</${prefix}f>` : "/>"}`;
  cell.body = cell.body.replace(/<((?:[\w.-]+:)?)f(?=[\s/>])(?:[^>"'/]|"[^"]*"|'[^']*')*(?:\/>|>[^]*?<\/\1f\s*>)/, () => formula);
}

/** A result in the words of the file: its type, and the text or number. Null for an empty cell. */
export type FileValue = { type: "n" | "str" | "b" | "e"; text: string } | null;

export function readFileValue({ attributes, body }: FileCell): FileValue {
  const text = /<((?:[\w.-]+:)?)v(?:\s[^>]*)?>([^]*?)<\/\1v\s*>/.exec(body)?.[2];
  const type = readAttribute(attributes, "t") ?? "n";
  return text === undefined || (type !== "n" && type !== "str" && type !== "b" && type !== "e") ? null : { type, text: unescape(text) };
}

/** Writes a result and leaves the formula and the format. */
export function writeFileValue(cell: FileCell, prefix: string, value: FileValue): void {
  const formula = /<((?:[\w.-]+:)?)f(?=[\s/>])(?:[^>"'/]|"[^"]*"|'[^']*')*(?:\/>|>[^]*?<\/\1f\s*>)/.exec(cell.body)?.[0] ?? "";
  const kept = dropAttributes(cell.attributes, "t");
  cell.attributes = value && value.type !== "n" ? `${kept} t="${value.type}"` : kept;
  cell.body = `${formula}${value ? `<${prefix}v>${escape(value.text)}</${prefix}v>` : ""}`;
}

/** The cell at a place, which is added when the file has none there. */
export function cellAt({ rows }: SheetData, row: number, col: number): FileCell {
  const line = place(rows, row, (item) => item.row, () => ({ row, attributes: "", cells: [] }));
  return place(line.cells, col, (item) => item.col, () => ({ col, attributes: "", body: "" }));
}

/** Finds an item in a sorted list, or puts a new one where it belongs. */
function place<T>(items: T[], at: number, positionOf: (item: T) => number, create: () => T): T {
  let [from, to] = [0, items.length];
  while (from < to) {
    const middle = (from + to) >> 1;
    if (positionOf(items[middle]!) < at) from = middle + 1;
    else to = middle;
  }
  const found = items[from];
  if (found && positionOf(found) === at) return found;
  const added = create();
  items.splice(from, 0, added);
  return added;
}

const ENTITIES: Record<string, string> = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };
export const unescape = (xml: string): string =>
  xml.includes("&")
    ? xml.replace(/&(?:#x([\da-f]+)|#(\d+)|(\w+));/gi, (entity, hex?: string, decimal?: string, name?: string) =>
        hex ? String.fromCodePoint(Number.parseInt(hex, 16)) : decimal ? String.fromCodePoint(Number(decimal)) : (ENTITIES[name ?? ""] ?? entity))
    : xml;
