import { type Figures, isKey, type Rows, rowsOf, type Shown, type Text, textOf } from "./figures.ts";
import { all, childOf, childrenOf, describe, type Element, escape, insertXml, pack, type Parts, readRelationships, readXml, removeNode, unpack, writeXml } from "./package.ts";

export const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
export const NS = `xmlns:w="${W}"`;

export type Block =
  | { type: "title" | "subtitle" | "heading" | "paragraph"; text: Text | Text[] }
  | { type: "table"; figure: string; /** The width of each column as a share of the page. */ widths: number[] };

const STYLES = { title: "Title", subtitle: "Subtitle", heading: "Heading1", paragraph: "Normal" };
/** The width between the margins of the template, in twentieths of a point. */
const PAGE_WIDTH = 9070;

/** Makes a Word document from a template. Its styles decide how the document looks. */
export function createDocument(template: Uint8Array, title: string, blocks: Block[], figures: Figures): Uint8Array {
  const parts = unpack(template);
  const name = documentPart(parts);
  const root = readXml(parts, name);
  const body = childOf(root, W, "body")!;
  const section = childOf(body, W, "sectPr") ?? null;
  for (const child of [...body.children]) if (child !== section) removeNode(child);
  let bookmark = 0;

  for (const block of blocks) {
    if (block.type === "table") {
      const rows = rowsOf(figures, block.figure);
      insertXml(body, tableXml(block.figure, rows, block.widths, PAGE_WIDTH, true), section);
      // Word needs a paragraph between a table and whatever follows it.
      insertXml(body, `<w:p ${NS}/>`, section);
      continue;
    }
    const runs = (Array.isArray(block.text) ? block.text : [block.text]).map((text) => {
      const run = runXml(textOf(figures, text));
      if (typeof text === "string") return run;
      bookmark += 1;
      return `<w:bookmarkStart w:id="${bookmark}" w:name="${text.figure}"/>${run}<w:bookmarkEnd w:id="${bookmark}"/>`;
    });
    insertXml(body, `<w:p ${NS}><w:pPr><w:pStyle w:val="${STYLES[block.type]}"/></w:pPr>${runs.join("")}</w:p>`, section);
  }
  if (!blocks.length) insertXml(body, `<w:p ${NS}/>`, section);
  writeXml(parts, name, root);
  writeExpected(parts, linkedKeys(root));
  describe(parts, title);
  return pack(parts);
}

/** What the document shows for each figure that is linked to the workbook. Empty when someone typed over it or deleted it. */
export function readFigures(bytes: Uint8Array): Shown {
  const parts = unpack(bytes);
  const root = readXml(parts, documentPart(parts));
  return [
    ...bookmarks(root).map(({ key, runs, broken }): Shown[number] => [key, broken ? "" : runs.map(runText).join("")]),
    ...tables(root).map(([key, table]): Shown[number] => [key, childrenOf(table, W, "tr").map((row) => childrenOf(row, W, "tc").map(cellText))]),
    ...without(readExpected(parts), linkedKeys(root)).map((key): Shown[number] => [key, ""]),
  ];
}

/** Brings every linked figure up to date and leaves the rest of the document alone, also what someone typed over a figure. */
export function writeFigures(bytes: Uint8Array, figures: Figures): Uint8Array {
  const parts = unpack(bytes);
  const name = documentPart(parts);
  const root = readXml(parts, name);
  for (const { key, runs, broken } of bookmarks(root)) {
    const content = figures[key]?.content;
    if (typeof content === "string" && !broken) writeRuns(runs, content);
  }
  for (const [key, table] of tables(root)) {
    const content = figures[key]?.content;
    // Writing between tracked changes would mix the new amount with the ones that were typed or struck out.
    if (Array.isArray(content) && !isTracked(table)) writeTable(table, content);
  }
  writeXml(parts, name, root);
  return pack(parts);
}

/** Keeps what the document says for a figure and stops following the workbook. */
export function unlinkFigure(bytes: Uint8Array, key: string): Uint8Array {
  const parts = unpack(bytes);
  const name = documentPart(parts);
  const root = readXml(parts, name);
  for (const bookmark of bookmarks(root)) if (bookmark.key === key) bookmark.marks.forEach(removeNode);
  for (const caption of all(root, W, "tblCaption")) if (caption.getAttributeNS(W, "val") === key) removeNode(caption);
  writeXml(parts, name, root);
  if (readExpected(parts).includes(key)) writeExpected(parts, readExpected(parts).filter((expected) => expected !== key));
  return pack(parts);
}

export function documentPart(parts: Parts): string {
  const name = readRelationships(parts, "").find(({ type }) => type.endsWith("/officeDocument"))?.target;
  if (!name || !parts[name]) throw new Error("This isn't a Word document.");
  return name;
}

/**
 * Word deletes a bookmark when someone types over all of its text, and the figure would then go stale without a word. So
 * the document also keeps a list of the keys it should have, as a document variable, which Word saves and doesn't show.
 */
const EXPECTED = "linkedFigures";

/** Empty for a document made before there was such a list. */
export function readExpected(parts: Parts): string[] {
  const settings = settingsPart(parts);
  const variable = settings && all(readXml(parts, settings), W, "docVar").find((element) => element.getAttributeNS(W, "name") === EXPECTED);
  return variable ? (variable.getAttributeNS(W, "val") ?? "").split(" ").filter(isKey) : [];
}

export function writeExpected(parts: Parts, keys: string[]): void {
  const settings = settingsPart(parts);
  if (!settings) return;
  const root = readXml(parts, settings);
  for (const element of all(root, W, "docVar")) if (element.getAttributeNS(W, "name") === EXPECTED) removeNode(element);
  // Word is strict about the order of settings, and these come right after `compat`.
  const list = childOf(root, W, "docVars") ?? insertXml(root, `<w:docVars ${NS}/>`, (childOf(root, W, "compat")?.nextSibling as Element | null | undefined) ?? childOf(root, W, "rsids") ?? null);
  insertXml(list, `<w:docVar ${NS} w:name="${EXPECTED}" w:val="${keys.join(" ")}"/>`);
  writeXml(parts, settings, root);
}

const settingsPart = (parts: Parts) => readRelationships(parts, documentPart(parts)).find(({ type, target }) => type.endsWith("/settings") && parts[target])?.target;

export const linkedKeys = (root: Element): string[] => [...bookmarks(root).map(({ key }) => key), ...tables(root).map(([key]) => key)];

/** The keys that are left after taking away the others, each as often as it comes up. */
export function without(keys: string[], others: string[]): string[] {
  const left = [...others];
  return keys.filter((key) => {
    const index = left.indexOf(key);
    if (index >= 0) left.splice(index, 1);
    return index < 0;
  });
}

export const runXml = (text: string) => `<w:r><w:t xml:space="preserve">${escape(text)}</w:t></w:r>`;

/** Whether a document has a style. One that wasn't made from our template lacks the style of the tables. */
export function hasStyle(parts: Parts, id: string): boolean {
  const styles = readRelationships(parts, documentPart(parts)).find(({ type, target }) => type.endsWith("/styles") && parts[target])?.target;
  return !!styles && all(readXml(parts, styles), W, "style").some((style) => style.getAttributeNS(W, "styleId") === id);
}

/** An id that no bookmark in the document has. */
export const freeId = (root: Element) => 1 + Math.max(0, ...all(root, W, "bookmarkStart").map((mark) => Number(mark.getAttributeNS(W, "id")) || 0));

/** How much text of a paragraph comes before a mark in it. `textOf` says what each element counts for. */
export function textBefore(paragraph: Element, mark: Element, textOf = (element: Element) => (element.localName === "t" ? (element.textContent ?? "") : "")): number {
  let length = 0;
  for (const element of [...paragraph.getElementsByTagName("*")]) {
    if (element === mark) break;
    // Tab stops in the look of a paragraph are called `tab` too, but only what is in a run is text.
    if (element.namespaceURI === W && (element.parentNode as Element | null)?.localName === "r") length += textOf(element).length;
  }
  return length;
}

/** Tables have the look of a style, or plain lines when the document doesn't have it. */
export function tableXml(key: string, rows: Rows, widths: number[], pageWidth: number, styled: boolean): string {
  const line = (side: string) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`;
  const [style, borders] = styled ? ['<w:tblStyle w:val="FigureTable"/>', ""] : ["", `<w:tblBorders>${["top", "bottom", "insideH"].map(line).join("")}</w:tblBorders>`];
  const columns = widths.map((share) => Math.round(share * pageWidth));
  const isNumber = columns.map((_, column) => holdsNumbers(rows, column));
  const row = (cells: Rows[number], index: number) =>
    `<w:tr><w:trPr><w:cantSplit/>${index ? "" : "<w:tblHeader/>"}</w:trPr>${columns
      .map((width, column) => {
        const align = isNumber[column] ? '<w:pPr><w:jc w:val="right"/></w:pPr>' : "";
        return `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr><w:p>${align}${runXml(String(cells[column] ?? ""))}</w:p></w:tc>`;
      })
      .join("")}</w:tr>`;
  return `<w:tbl ${NS}><w:tblPr>${style}<w:tblW w:w="${Math.round(pageWidth)}" w:type="dxa"/>${borders}<w:tblLayout w:type="fixed"/><w:tblLook w:val="0020" w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/><w:tblCaption w:val="${key}"/></w:tblPr><w:tblGrid>${columns.map((width) => `<w:gridCol w:w="${width}"/>`).join("")}</w:tblGrid>${rows.map(row).join("")}</w:tbl>`;
}

/** Whether a column reads as amounts, which are set to the right. Empty cells don't count. */
export function holdsNumbers(rows: Rows, column: number): boolean {
  const cells = rows.slice(1).map((row) => String(row[column] ?? "")).filter(Boolean);
  return cells.length > 0 && cells.every((cell) => /^(-|[+-]?\(?(\p{Sc}|[A-Z]{2,3})? ?-?[\d,.]+%?\)?)$/u.test(cell));
}

interface Bookmark {
  key: string;
  /** What is between its start and its end. */
  runs: Element[];
  marks: Element[];
  /**
   * Someone typed over the figure. Editors put new text beside a bookmark, so it is then empty or covers only the rest:
   * 999,100 typed over 107,100 leaves it on ",100". Writing there would make a number that nobody meant. The same goes for
   * tracked changes inside it, and for a figure that was split over two paragraphs.
   */
  broken: boolean;
}

export function bookmarks(root: Element): Bookmark[] {
  return all(root, W, "bookmarkStart").flatMap((start) => {
    const key = start.getAttributeNS(W, "name");
    if (!isKey(key)) return [];
    const id = start.getAttributeNS(W, "id");
    const runs: Element[] = [];
    let mixed = false;
    for (let node = start.nextSibling; node; node = node.nextSibling) {
      const element = node as Element;
      if (element.localName === "bookmarkEnd" && element.getAttributeNS(W, "id") === id) {
        const broken = mixed || !runs.some(runText) || /[\w.,+-]$/.test(textBeside(start, "previousSibling")) || /^([\w%]|[.,]\d)/.test(textBeside(element, "nextSibling"));
        return [{ key, runs, marks: [start, element], broken }];
      }
      if (element.localName === "r") runs.push(element);
      else if (holdsText(element)) mixed = true;
    }
    const end = all(root, W, "bookmarkEnd").filter((element) => element.getAttributeNS(W, "id") === id);
    return [{ key, runs: [], marks: [start, ...end], broken: true }];
  });
}

const holdsText = (element: Element) => ["t", "delText"].some((name) => all(element, W, name).length > 0);
const isTracked = (table: Element) => ["ins", "del", "moveFrom", "moveTo"].some((name) => all(table, W, name).length > 0);

/** The text of the paragraph before or after an element. */
function textBeside(element: Element, direction: "previousSibling" | "nextSibling"): string {
  let text = "";
  for (let node = element[direction]; node; node = node[direction]) {
    const beside = all(node as Element, W, "t").map((part) => part.textContent ?? "").join("");
    text = direction === "nextSibling" ? text + beside : beside + text;
  }
  return text;
}

export const tables = (root: Element): [string, Element][] =>
  all(root, W, "tblCaption").flatMap((caption) => {
    const key = caption.getAttributeNS(W, "val");
    return isKey(key) ? [[key, caption.parentNode!.parentNode as Element] as [string, Element]] : [];
  });

export const runText = (run: Element) => all(run, W, "t").map((text) => text.textContent ?? "").join("");
const cellText = (cell: Element) =>
  all(cell, W, "p")
    .map((paragraph) => all(paragraph, W, "r").map(runText).join(""))
    .join("\n");

/** Puts text in the first run, which keeps its look, and drops the others. */
function writeRuns([first, ...others]: Element[], text: string): void {
  if (!first) return;
  for (const child of [...first.children]) if (child.localName !== "rPr") removeNode(child);
  insertXml(first, `<w:t ${NS} xml:space="preserve">${escape(text)}</w:t>`);
  others.forEach(removeNode);
}

function writeCell(cell: Element, text: string): void {
  if (cellText(cell) === text) return;
  const [paragraph, ...others] = childrenOf(cell, W, "p");
  if (!paragraph) return;
  others.forEach(removeNode);
  const runs = all(paragraph, W, "r");
  if (runs.length) writeRuns(runs, text);
  else insertXml(paragraph, runXml(text).replace("<w:r>", `<w:r ${NS}>`));
}

function writeTable(table: Element, rows: Rows): void {
  const existing = childrenOf(table, W, "tr");
  // Someone added, removed or merged columns, so it is unclear which amount belongs where.
  if (existing.some((row) => childrenOf(row, W, "tc").length !== rows[0]?.length)) return;
  const pattern = existing[1] ?? existing[0];
  if (!pattern) return;
  while (existing.length < rows.length) {
    const added = pattern.cloneNode(true) as Element;
    table.insertBefore(added, existing.at(-1)!.nextSibling);
    existing.push(added);
  }
  existing.splice(rows.length).forEach(removeNode);
  existing.forEach((row, index) => childrenOf(row, W, "tc").forEach((cell, column) => writeCell(cell, String(rows[index]![column] ?? ""))));
}
