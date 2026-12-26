import { addChart, readChart, writeChart } from "./chart.ts";
import { holdsNumbers } from "./document.ts";
import { type Figure, type Figures, isKey, isValue, type Rows, rowsOf, type Shown, SLIDE_ROWS, type Text, textOf, widthsOf } from "./figures.ts";
import { addPart, all, childOf, childrenOf, describe, type Element, escape, insertXml, OFFICE, pack, type Parts, prune, readRelationships, readXml, relate, removeNode, removeRelationship, unpack, writeXml } from "./package.ts";

export const P = "http://schemas.openxmlformats.org/presentationml/2006/main";
export const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const NS = `xmlns:p="${P}" xmlns:a="${A}" xmlns:r="${OFFICE}"`;
const SLIDE = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml";

export type Slide =
  | { type: "title"; title: Text; subtitle: Text }
  | { type: "text"; title: Text; points: Text }
  | { type: "figures"; title: Text; items: { label?: string; value: Text; note?: Text }[] }
  | { type: "chart"; title: Text; figure: string; note: Text }
  | { type: "table"; title: Text; figure: string; /** The width of each column as a share of the table. */ widths: number[] };

/** Which layout of the template each kind of slide uses. */
const LAYOUTS = { title: "title", text: "obj", figures: "titleOnly", chart: "titleOnly", table: "titleOnly" };

/** Distances on a slide are in EMU, 914,400 to the inch. The template's slides are 13.33 by 7.5 inches. */
const TEMPLATE = { width: 12192000, height: 6858000 };
const AREA = { x: 609600, y: 1524000, width: 10972800, height: 4724400 };
const GAP = 304800;
const ROW_HEIGHT = 420000;
const EMU_PER_POINT = 12700;
/** The widest a digit gets in the template's bold font, as a share of its size. */
const CHARACTER_WIDTH = 0.6;

const PROMPT = "Add your points here";

export interface Box {
  x: number;
  y: number;
  width: number;
  height: number;
}

/** Makes a PowerPoint file from a template. Its layouts, fonts and colours decide how the slides look. */
export function createSlides(template: Uint8Array, title: string, slides: Slide[], figures: Figures): Uint8Array {
  const parts = unpack(template);
  slides.forEach((slide, index) => insertSlide(parts, slide, figures, index));
  describe(parts, title);
  return pack(parts);
}

export function addSlide(bytes: Uint8Array, at: number): Uint8Array {
  const parts = unpack(bytes);
  insertSlide(parts, { type: "text", title: "New slide", points: PROMPT }, {}, at);
  return pack(parts);
}

/**
 * Puts a linked figure in the free space of a slide, or on a new slide after it when there is no room. `taken` is where
 * the objects of the slide are, by the id they have in the file. Returns the slide that has the figure.
 */
export function insertFigure(bytes: Uint8Array, at: number, key: string, figure: Figure, taken: (Box & { id: string })[]): { file: Uint8Array; at: number } {
  const { label, content } = figure;
  if (Array.isArray(content) && content.length > SLIDE_ROWS) throw new Error(`This table has ${content.length} rows, and a slide has room for ${SLIDE_ROWS}. Select fewer rows.`);
  const parts = unpack(bytes);
  const figures = { [key]: figure };
  const area = areaOf(parts);
  const value = isValue(content);
  const width = value ? Math.round((area.width - 2 * GAP) / 3) : area.width;
  const height = Array.isArray(content) ? ROW_HEIGHT * content.length : 1231900;
  const part = slideParts(parts)[at];
  const root = part && readXml(parts, part);
  // The words that a new slide asks for are not in the way.
  const prompts = root ? childrenOf(all(root, P, "spTree")[0]!, P, "sp").filter((object) => readBody(object) === PROMPT) : [];
  const ignored = prompts.map((object) => all(object, P, "cNvPr")[0]?.getAttribute("id"));
  const box = freeBox(area, { width, height }, taken.filter(({ id }) => !ignored.includes(id)));
  if (!part || !root || !box) {
    const slide: Slide = Array.isArray(content)
      ? { type: "table", title: label, figure: key, widths: widthsOf(content) }
      : value
        ? { type: "figures", title: label, items: [{ value: { figure: key } }] }
        : { type: "text", title: label, points: { figure: key } };
    const next = part ? at + 1 : at;
    insertSlide(parts, slide, figures, next);
    return { file: pack(parts), at: next };
  }
  prompts.forEach(removeNode);
  const tree = all(root, P, "spTree")[0]!;
  const id = Math.max(1, ...all(root, P, "cNvPr").map((properties) => Number(properties.getAttribute("id")))) + 1;
  const shapes = Array.isArray(content)
    ? [tableXml(id, key, content, widthsOf(content), box)]
    : [
        textBoxXml(id, "Text", label, { ...box, height: 400050 }, { size: 16, muted: true }),
        textBoxXml(id + 1, key, content, { ...box, y: box.y + 400050, height: 831850 }, value ? { size: valueSize(width, content.length, 44), bold: true } : { size: 18 }),
      ];
  for (const shape of shapes) insertXml(tree, shape, childOf(tree, P, "extLst") ?? null);
  writeXml(parts, part, root);
  return { file: pack(parts), at };
}

/** The first place, from the top and the left, where a box touches nothing. */
function freeBox(area: Box, { width, height }: Pick<Box, "width" | "height">, taken: Box[]): Box | null {
  const step = GAP / 4;
  for (let y = area.y; y + height <= area.y + area.height; y += step) {
    for (let x = area.x; x + width <= area.x + area.width + 1; x += width + GAP) {
      if (!taken.some((other) => x < other.x + other.width && other.x < x + width && y < other.y + other.height + step && other.y < y + height + step)) return { x, y, width, height };
    }
  }
  return null;
}

/** The part of a slide below its title, for the size of the slides in this file. */
function areaOf(parts: Parts): Box {
  const size = childOf(readXml(parts, presentationPart(parts)), P, "sldSz");
  const [across, down] = [(Number(size?.getAttribute("cx")) || TEMPLATE.width) / TEMPLATE.width, (Number(size?.getAttribute("cy")) || TEMPLATE.height) / TEMPLATE.height];
  return { x: Math.round(AREA.x * across), y: Math.round(AREA.y * down), width: Math.round(AREA.width * across), height: Math.round(AREA.height * down) };
}

/** The size at which an amount still fits on one line, in points. */
const valueSize = (width: number, longest: number, most: number) => Math.min(most, Math.floor(width / EMU_PER_POINT / (CHARACTER_WIDTH * longest)));

export function moveSlide(bytes: Uint8Array, from: number, to: number): Uint8Array {
  return editPresentation(bytes, (_parts, _name, list) => {
    const slides = childrenOf(list, P, "sldId");
    const slide = slides[from];
    if (!slide || !slides[to]) throw new Error("There is no slide there.");
    list.insertBefore(slide, to > from ? slides[to].nextSibling : slides[to]);
  });
}

export function deleteSlide(bytes: Uint8Array, at: number): Uint8Array {
  return editPresentation(bytes, (parts, name, list, root) => {
    const slide = childrenOf(list, P, "sldId")[at];
    if (!slide) throw new Error("There is no slide there.");
    const [id, relation] = [slide.getAttribute("id"), slide.getAttributeNS(OFFICE, "id")];
    removeNode(slide);
    // Sections and custom shows also name the slide, and PowerPoint calls a file damaged when they name a missing one.
    for (const other of [...root.getElementsByTagName("*")]) {
      if ((other.localName === "sldId" && other.getAttribute("id") === id) || (other.localName === "sld" && other.getAttributeNS(OFFICE, "id") === relation)) removeNode(other);
    }
    removeRelationship(parts, name, relation ?? "");
    writeXml(parts, name, root);
    prune(parts);
  });
}

function editPresentation(bytes: Uint8Array, edit: (parts: Parts, name: string, list: Element, root: Element) => void): Uint8Array {
  const parts = unpack(bytes);
  const name = presentationPart(parts);
  const root = readXml(parts, name);
  edit(parts, name, slideList(root), root);
  writeXml(parts, name, root);
  return pack(parts);
}

/** What the slides show for each figure that is linked to the workbook. */
export function readFigures(bytes: Uint8Array): Shown {
  const parts = unpack(bytes);
  const shown: Shown = [];
  for (const part of slideParts(parts)) {
    for (const { key, object, chart } of linked(parts, part, readXml(parts, part))) {
      const table = all(object, A, "tbl")[0];
      if (chart) shown.push([key, readChart(parts, chart)]);
      else if (table) shown.push([key, childrenOf(table, A, "tr").map((row) => childrenOf(row, A, "tc").map(readBody))]);
      else shown.push([key, readBody(object)]);
    }
  }
  return shown;
}

/** Brings every linked figure up to date and leaves the rest of the slides alone. */
export function writeFigures(bytes: Uint8Array, figures: Figures): Uint8Array {
  const parts = unpack(bytes);
  for (const part of slideParts(parts)) {
    const root = readXml(parts, part);
    for (const { key, object, chart } of linked(parts, part, root)) {
      const content = figures[key]?.content;
      const table = all(object, A, "tbl")[0];
      if (Array.isArray(content) && chart) writeChart(parts, chart, content);
      else if (Array.isArray(content) && table) writeTable(object, table, content);
      else if (typeof content === "string" && !chart && !table) writeBody(object, content);
    }
    writeXml(parts, part, root);
  }
  return pack(parts);
}

/** Keeps what the slides say for a figure and stops following the workbook. */
export function unlinkFigure(bytes: Uint8Array, key: string): Uint8Array {
  const parts = unpack(bytes);
  for (const part of slideParts(parts)) {
    const root = readXml(parts, part);
    for (const properties of all(root, P, "cNvPr")) if (properties.getAttribute("name") === key) properties.setAttribute("name", "Text");
    writeXml(parts, part, root);
  }
  return pack(parts);
}

function presentationPart(parts: Parts): string {
  const name = readRelationships(parts, "").find(({ type }) => type.endsWith("/officeDocument"))?.target;
  if (!name || !parts[name] || readXml(parts, name).localName !== "presentation") throw new Error("This isn't a PowerPoint file.");
  return name;
}

function slideList(root: Element): Element {
  const list = childOf(root, P, "sldIdLst");
  if (list) return list;
  const before = childOf(root, P, "sldSz") ?? childOf(root, P, "notesSz") ?? null;
  return insertXml(root, `<p:sldIdLst ${NS}/>`, before);
}

function slideParts(parts: Parts): string[] {
  const name = presentationPart(parts);
  const targets = new Map(readRelationships(parts, name).map(({ id, target }) => [id, target]));
  return childrenOf(slideList(readXml(parts, name)), P, "sldId").flatMap((slide) => targets.get(slide.getAttributeNS(OFFICE, "id") ?? "") ?? []);
}

/** Objects on a slide whose name is a key. PowerPoint shows these names in its Selection Pane and keeps them. */
function linked(parts: Parts, part: string, root: Element): { key: string; object: Element; chart: string | undefined }[] {
  const targets = new Map(readRelationships(parts, part).map(({ id, target }) => [id, target]));
  return all(root, P, "cNvPr").flatMap((properties) => {
    const key = properties.getAttribute("name");
    if (!isKey(key)) return [];
    const object = properties.parentNode!.parentNode as Element;
    const chart = all(object, C, "chart")[0];
    return [{ key, object, chart: chart && targets.get(chart.getAttributeNS(OFFICE, "id") ?? "") }];
  });
}

export const paragraphText = (paragraph: Element) =>
  [...paragraph.children].map((child) => (child.localName === "br" ? "\n" : (childOf(child, A, "t")?.textContent ?? ""))).join("");

const readBody = (holder: Element) => all(holder, A, "p").map(paragraphText).join("\n");

/** Replaces the text of an object or a cell and keeps the look of its first run. */
function writeBody(holder: Element, text: string): void {
  if (readBody(holder) === text) return;
  const [paragraph, ...others] = all(holder, A, "p");
  if (!paragraph) return;
  others.forEach(removeNode);
  const look = all(paragraph, A, "rPr")[0];
  const end = childOf(paragraph, A, "endParaRPr") ?? null;
  for (const child of [...paragraph.children]) if (["r", "br", "fld"].includes(child.localName ?? "")) removeNode(child);
  const run = insertXml(paragraph, `<a:r ${NS}><a:t>${escape(text)}</a:t></a:r>`, end);
  if (look) run.insertBefore(look, run.firstChild);
}

function writeTable(object: Element, table: Element, rows: Rows): void {
  const existing = childrenOf(table, A, "tr");
  // Someone added or removed columns, so it is unclear which amount belongs where.
  if (existing.some((row) => childrenOf(row, A, "tc").length !== rows[0]?.length)) return;
  const pattern = existing[1] ?? existing[0];
  if (!pattern) return;
  while (existing.length < rows.length) {
    const added = pattern.cloneNode(true) as Element;
    table.insertBefore(added, existing.at(-1)!.nextSibling);
    existing.push(added);
  }
  existing.splice(rows.length).forEach(removeNode);
  existing.forEach((row, index) => childrenOf(row, A, "tc").forEach((cell, column) => writeBody(cell, String(rows[index]![column] ?? ""))));
  const height = existing.reduce((sum, row) => sum + Number(row.getAttribute("h")), 0);
  childOf(childOf(object, P, "xfrm"), A, "ext")?.setAttribute("cy", String(height));
}

function insertSlide(parts: Parts, slide: Slide, figures: Figures, at: number): void {
  const presentation = presentationPart(parts);
  const area = areaOf(parts);
  let id = 1;
  const next = () => (id += 1);
  const placeholder = (type: string, text: Text, name: string) =>
    `<p:sp><p:nvSpPr><p:cNvPr id="${next()}" name="${typeof text === "string" ? name : text.figure}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph ${type}/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${paragraphsXml(textOf(figures, text))}</p:txBody></p:sp>`;
  const textBox = (text: Text, box: Box, look: Look) => textBoxXml(next(), typeof text === "string" ? "Text" : text.figure, textOf(figures, text), box, look);

  const shapes = [placeholder(slide.type === "title" ? 'type="ctrTitle"' : 'type="title"', slide.title, "Title")];
  let chart: string | null = null;
  if (slide.type === "title") shapes.push(placeholder('type="subTitle" idx="1"', slide.subtitle, "Subtitle"));
  if (slide.type === "text") shapes.push(placeholder('idx="1"', slide.points, "Text"));
  if (slide.type === "figures") {
    const width = Math.round((area.width - GAP * (slide.items.length - 1)) / slide.items.length);
    // Everything on one slide has the same size, at which the longest amount still fits on a line.
    const longest = Math.max(...slide.items.map(({ value }) => textOf(figures, value).length));
    const size = valueSize(width, longest, slide.items.length > 3 ? 32 : 44);
    slide.items.forEach(({ label, value, note }, index) => {
      const x = area.x + index * (width + GAP);
      shapes.push(
        lineXml(next(), { x, y: area.y + 457200, width, height: 0 }),
        ...(label === undefined ? [] : [textBox(label, { x, y: area.y + 533400, width, height: 400050 }, { size: 16, muted: true })]),
        textBox(value, { x, y: area.y + 933450, width, height: 831850 }, { size, bold: true }),
        ...(note === undefined ? [] : [textBox(note, { x, y: area.y + 1765300, width, height: 685800 }, { size: 16, muted: true })]),
      );
    });
  }
  if (slide.type === "chart") {
    chart = addChart(parts, rowsOf(figures, slide.figure));
    shapes.push(textBox(slide.note, { ...area, y: 1295400, height: 370000 }, { size: 14, muted: true }));
  }
  if (slide.type === "table") shapes.push(tableXml(next(), slide.figure, rowsOf(figures, slide.figure), slide.widths, area));

  // The slide names its chart by a relationship, so the part has to exist before its content is complete.
  const part = addPart(parts, "ppt/slides/slide#.xml", SLIDE, `<p:sld ${NS}/>`);
  relate(parts, part, "slideLayout", layoutPart(parts, presentation, LAYOUTS[slide.type]));
  if (chart && slide.type === "chart") {
    const box = { ...area, y: 1752600, height: 4495800 };
    shapes.push(
      `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${next()}" name="${slide.figure}" descr="${escape(figures[slide.figure]!.label)}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>${boxXml("p:xfrm", box)}<a:graphic><a:graphicData uri="${C}"><c:chart xmlns:c="${C}" r:id="${relate(parts, part, "chart", chart)}"/></a:graphicData></a:graphic></p:graphicFrame>`,
    );
  }
  writeXml(
    parts,
    part,
    `<p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>${shapes.join("")}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`,
  );

  const relation = relate(parts, presentation, "slide", part);
  const root = readXml(parts, presentation);
  const list = slideList(root);
  const slides = childrenOf(list, P, "sldId");
  const number = Math.max(255, ...slides.map((other) => Number(other.getAttribute("id")))) + 1;
  insertXml(list, `<p:sldId ${NS} id="${number}" r:id="${relation}"/>`, slides[at] ?? null);
  writeXml(parts, presentation, root);
}

/** The layout made for this kind of slide, or the first one when a template doesn't have it. */
function layoutPart(parts: Parts, presentation: string, type: string): string {
  const layouts = readRelationships(parts, presentation)
    .filter((relation) => relation.type.endsWith("/slideMaster"))
    .flatMap(({ target }) => readRelationships(parts, target))
    .filter((relation) => relation.type.endsWith("/slideLayout"))
    .map(({ target }) => target);
  const layout = layouts.find((part) => readXml(parts, part).getAttribute("type") === type) ?? layouts[0];
  if (!layout) throw new Error("This file has no slide layouts.");
  return layout;
}

const boxXml = (name: string, { x, y, width, height }: Box) => `<${name}><a:off x="${x}" y="${y}"/><a:ext cx="${width}" cy="${height}"/></${name}>`;

interface Look {
  /** In points. */
  size: number;
  bold?: boolean;
  muted?: boolean;
}

/** One paragraph for each line of text. Without a look, the text follows the layout. */
function paragraphsXml(text: string, look?: Look, align = ""): string {
  const attributes = look ? ` sz="${look.size * 100}"${look.bold ? ' b="1"' : ""}` : "";
  const color = look?.muted ? '<a:solidFill><a:schemeClr val="accent6"/></a:solidFill>' : "";
  const run = `<a:rPr lang="en-US"${attributes}>${color}</a:rPr>`;
  return text
    .split("\n")
    .map((line) => `<a:p>${align}<a:r>${run}<a:t>${escape(line)}</a:t></a:r></a:p>`)
    .join("");
}

export const textBoxXml = (id: number, name: string, text: string, box: Box, look: Look) =>
  `<p:sp ${NS}><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${boxXml("a:xfrm", box)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square" lIns="0" rIns="0"/><a:lstStyle/>${paragraphsXml(text, look)}</p:txBody></p:sp>`;

const lineXml = (id: number, box: Box) =>
  `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="Line"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>${boxXml("a:xfrm", box)}<a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="19050"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:ln></p:spPr></p:cxnSp>`;

function tableXml(id: number, key: string, rows: Rows, widths: number[], { x, y, width }: Box): string {
  const columns = widths.map((share) => Math.round(share * width));
  const isNumber = columns.map((_, column) => holdsNumbers(rows, column));
  const none = ["L", "R", "T"].map((side) => `<a:ln${side} w="0"><a:noFill/></a:ln${side}>`).join("");
  const cell = (text: string, row: number, column: number) => {
    const line = row ? '<a:lnB w="6350"><a:solidFill><a:srgbClr val="E2E2E2"/></a:solidFill></a:lnB>' : '<a:lnB w="19050"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:lnB>';
    const align = isNumber[column] ? '<a:pPr algn="r"/>' : "";
    return `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${paragraphsXml(text, { size: 14, bold: !row }, align)}</a:txBody><a:tcPr marL="72000" marR="72000" anchor="ctr">${none}${line}<a:noFill/></a:tcPr></a:tc>`;
  };
  const body = rows.map((row, index) => `<a:tr h="${ROW_HEIGHT}">${columns.map((_, column) => cell(String(row[column] ?? ""), index, column)).join("")}</a:tr>`);
  return `<p:graphicFrame ${NS}><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${key}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>${boxXml("p:xfrm", { x, y, width, height: ROW_HEIGHT * rows.length })}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1"/><a:tblGrid>${columns.map((width) => `<a:gridCol w="${width}"/>`).join("")}</a:tblGrid>${body.join("")}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
}
