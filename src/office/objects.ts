// Adapted from the playground of react-pptx (MIT, © 2026 Extend AI): https://github.com/extend-hq/react-pptx
import type { SlideNode } from "@extend-ai/react-pptx";
import { all, childOf, childrenOf, type Element, insertXml, pack, readXml, removeNode, unpack, writeXml } from "./package.ts";
import { A, P, paragraphText, textBoxXml } from "./slides.ts";

export interface Bounds {
  x: number;
  y: number;
  width: number;
  height: number;
}

export interface ObjectText {
  /** `source` is the paragraph it was before the edit, whose look it keeps. */
  paragraphs: { text: string; source?: number }[];
  /** Where the text is, for a table. */
  cell?: { row: number; column: number };
}

export const moveObject = (bytes: Uint8Array, node: SlideNode, bounds: Bounds) =>
  editObject(bytes, node, (object) => {
    const { transform, editing } = node;
    if (![bounds.x, bounds.y, bounds.width, bounds.height].every(Number.isFinite) || bounds.width <= 0 || bounds.height <= 0) {
      throw new Error("An object needs a width and a height.");
    }
    if (editing?.locks?.noMove && (bounds.x !== transform.x || bounds.y !== transform.y)) throw new Error("This object can't be moved.");
    if (editing?.locks?.noResize && (bounds.width !== transform.width || bounds.height !== transform.height)) throw new Error("This object can't be resized.");
    writeBounds(object, node, bounds);
  });

export const writeText = (bytes: Uint8Array, node: SlideNode, { paragraphs, cell }: ObjectText) =>
  editObject(bytes, node, (object) => {
    if (node.editing?.locks?.noTextEdit) throw new Error("The text of this object is locked.");
    const row = cell && childrenOf(all(object, A, "tbl")[0]!, A, "tr")[cell.row];
    const body = cell ? childOf(row && childrenOf(row, A, "tc")[cell.column], A, "txBody") : childOf(object, P, "txBody");
    if (!body) throw new Error("This text can't be edited.");
    const before = childrenOf(body, A, "p");
    const after = (paragraphs.length ? paragraphs : [{ text: "" }]).map(({ text, source }, index) => {
      const pattern = before[source ?? index] ?? before.at(-1);
      const paragraph = pattern ? (pattern.cloneNode(true) as Element) : body.ownerDocument!.createElementNS(A, "a:p");
      replaceText(paragraph, text.replace(/\r\n?/g, "\n"));
      return paragraph;
    });
    before.forEach(removeNode);
    for (const paragraph of after) body.appendChild(paragraph);
  });

export const deleteObject = (bytes: Uint8Array, node: SlideNode) => editObject(bytes, node, removeNode);

/** Adds an empty text box to a slide, given by the part of the file it is stored in. */
export function addTextBox(bytes: Uint8Array, part: string): Uint8Array {
  const parts = unpack(bytes);
  const root = readXml(parts, part);
  const tree = all(root, P, "spTree")[0]!;
  const id = Math.max(1, ...all(root, P, "cNvPr").map((properties) => Number(properties.getAttribute("id")))) + 1;
  const box = { x: 3657600, y: 2971800, width: 4876800, height: 461665 };
  insertXml(tree, textBoxXml(id, "Text", "Text", box, { size: 18 }), childOf(tree, P, "extLst") ?? null);
  writeXml(parts, part, root);
  return pack(parts);
}

function editObject(bytes: Uint8Array, { sourcePart, sourceId, editing }: SlideNode, edit: (object: Element) => void): Uint8Array {
  if (!sourcePart || !sourceId) throw new Error("This object can't be edited.");
  if (editing?.locks?.noSelection) throw new Error("This object is locked.");
  const parts = unpack(bytes);
  const root = readXml(parts, sourcePart);
  const found = all(root, P, "cNvPr").filter((properties) => properties.getAttribute("id") === sourceId);
  // An id should be unique, but damaged files repeat them. Editing the wrong object would be worse than refusing.
  if (found.length !== 1) throw new Error("This object can't be found in the file.");
  edit(found[0]!.parentNode!.parentNode as Element);
  writeXml(parts, sourcePart, root);
  return pack(parts);
}

/** Changes only the characters that differ, so that the words around an edit keep their own look. */
function replaceText(paragraph: Element, text: string): void {
  const runs = [...paragraph.children].filter((child) => ["r", "br", "fld"].includes(child.localName ?? ""));
  const textOf = (run: Element) => (run.localName === "br" ? "\n" : (childOf(run, A, "t")?.textContent ?? ""));
  const before = paragraphText(paragraph);
  if (before === text) return;
  let start = 0;
  while (start < before.length && start < text.length && before[start] === text[start]) start += 1;
  let end = before.length;
  let textEnd = text.length;
  while (end > start && textEnd > start && before[end - 1] === text[textEnd - 1]) {
    end -= 1;
    textEnd -= 1;
  }

  const head: Element[] = [];
  const tail: Element[] = [];
  let look: Element | undefined;
  let offset = 0;
  for (const run of runs) {
    const value = textOf(run);
    const next = offset + value.length;
    if (run.localName !== "br" && offset <= start) look = childOf(run, A, "rPr");
    const slice = (from: number, to: number) => {
      const part = run.cloneNode(true) as Element;
      const content = childOf(part, A, "t");
      if (content) content.textContent = value.slice(from, to);
      return part;
    };
    if (offset < start) head.push(slice(0, Math.min(value.length, start - offset)));
    if (next > end) tail.push(slice(Math.max(0, end - offset), value.length));
    offset = next;
  }

  const document = paragraph.ownerDocument!;
  const middle = text
    .slice(start, textEnd)
    .split("\n")
    .flatMap((line, index) => {
      const added: Element[] = index ? [document.createElementNS(A, "a:br")] : [];
      if (!line) return added;
      const run = document.createElementNS(A, "a:r");
      if (look) run.appendChild(look.cloneNode(true));
      const content = document.createElementNS(A, "a:t");
      content.textContent = line;
      run.appendChild(content);
      return [...added, run];
    });
  runs.forEach(removeNode);
  const last = childOf(paragraph, A, "endParaRPr") ?? null;
  for (const run of [...head, ...middle, ...tail]) paragraph.insertBefore(run, last);
}

function writeBounds(object: Element, node: SlideNode, bounds: Bounds): void {
  const { transform } = node;
  const document = object.ownerDocument!;
  const isFrame = object.localName === "graphicFrame";
  const isGroup = object.localName === "grpSp";
  const holder = isFrame ? object : childOf(object, P, isGroup ? "grpSpPr" : "spPr");
  if (!holder) throw new Error("This object can't be resized.");
  const namespace = isFrame ? P : A;
  let place = childOf(holder, namespace, "xfrm");
  if (!place) {
    // The object took its place from the layout. From here on it has its own.
    place = document.createElementNS(namespace, isFrame ? "p:xfrm" : "a:xfrm");
    holder.insertBefore(place, isFrame ? (childOf(holder, A, "graphic") ?? null) : holder.firstChild);
    if (transform.rotation) place.setAttribute("rot", String(Math.round(transform.rotation * 60000)));
    if (transform.flipHorizontal) place.setAttribute("flipH", "1");
    if (transform.flipVertical) place.setAttribute("flipV", "1");
  }
  const set = (name: string, values: Record<string, number>, before: Element | null = null) => {
    let element = childOf(place, A, name);
    if (!element) {
      element = document.createElementNS(A, `a:${name}`);
      place.insertBefore(element, before);
    }
    for (const [attribute, value] of Object.entries(values)) element.setAttribute(attribute, String(Math.round(value)));
    return element;
  };
  const missing = (name: string) => isGroup && !childOf(place, A, name);
  const size = set("ext", { cx: bounds.width, cy: bounds.height }, childOf(place, A, "chOff") ?? null);
  set("off", { x: bounds.x, y: bounds.y }, size);
  if (node.type === "group") {
    // What is inside a group is measured in the group's own space, which has to stay as it was.
    const space = node.childTransform ?? { ...transform, x: 0, y: 0 };
    if (missing("chOff")) set("chOff", { x: space.x, y: space.y }, childOf(place, A, "chExt") ?? null);
    if (missing("chExt")) set("chExt", { cx: space.width, cy: space.height });
  }
  if (node.type === "table") {
    const scale = (name: string, attribute: string, factor: number) => {
      for (const element of all(object, A, name)) element.setAttribute(attribute, String(Math.round(Number(element.getAttribute(attribute)) * factor)));
    };
    scale("gridCol", "w", bounds.width / transform.width);
    scale("tr", "h", bounds.height / transform.height);
  }
}
