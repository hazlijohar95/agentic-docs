import { bookmarks, documentPart, freeId, hasStyle, linkedKeys, NS, readExpected, runXml, tableXml, textBefore, W, without, writeExpected } from "./document.ts";
import { type Figure, widthsOf } from "./figures.ts";
import { all, childOf, childrenOf, type Element, escape, insertXml, pack, readXml, removeNode, unpack, writeXml } from "./package.ts";

/**
 * Where someone is in a document: at a caret, or with words selected. The words of the paragraph are given too, so that
 * a figure never ends up in another paragraph than the one on the screen.
 */
export interface Place {
  /** Which paragraph or table of the document, from 0. */
  block: number;
  /** Which paragraph in it, for a table. */
  cell?: { row: number; column: number; paragraph: number };
  before: string;
  selected: string;
  after: string;
}

/** The width between the margins when a document doesn't say, in twentieths of a point. */
const TEXT_WIDTH = 9070;

/**
 * Puts a linked figure in a document. Text goes to the caret, or replaces the words that are selected. A table goes below
 * the paragraph. Without a place, or when the paragraph can't be found, the figure gets a paragraph of its own.
 *
 * `end` is how far into its paragraph the text of the figure ends, or null when it isn't in the paragraph of the caret.
 */
export function insertFigure(bytes: Uint8Array, key: string, { label, content }: Figure, place: Place | null): { file: Uint8Array; end: number | null } {
  const parts = unpack(bytes);
  const name = documentPart(parts);
  const root = readXml(parts, name);
  const body = childOf(root, W, "body")!;
  const lost = without(readExpected(parts), linkedKeys(root));
  const block = place ? blocksIn(body)[place.block] : undefined;
  const paragraph = block && place ? paragraphAt(block, place) : undefined;

  let end: number | null = null;
  if (typeof content === "string" && place && paragraph) end = writeAt(root, paragraph, place, key, content);
  else {
    const parent = (block?.parentNode as Element | undefined) ?? body;
    // An empty paragraph is where the figure was meant to go. What follows a figure at the end is only the page setup.
    const isEmpty = block && block === paragraph && !block.getElementsByTagNameNS(W, "r").length;
    const next = isEmpty ? block : block ? nextElement(block) : (childOf(body, W, "sectPr") ?? null);
    if (typeof content === "string") {
      insertXml(parent, `<w:p ${NS}>${runXml(`${label}: `)}${linkXml(freeId(root), key, runXml(content))}</w:p>`, next);
    } else {
      const gap = () => insertXml(parent, `<w:p ${NS}/>`, next);
      const previous = next ? previousElement(next) : [...parent.children].at(-1);
      // Word makes one table of two that touch, and needs a paragraph after the last one.
      if (previous?.localName === "tbl") gap();
      insertXml(parent, tableXml(key, content, widthsOf(content), textWidth(root), hasStyle(parts, "FigureTable")), next);
      if (next?.localName !== "p") gap();
    }
  }
  writeXml(parts, name, root);
  writeExpected(parts, [...linkedKeys(root), ...lost]);
  return { file: pack(parts), end };
}

const linkXml = (id: number, key: string, run: string) => `<w:bookmarkStart w:id="${id}" w:name="${key}"/>${run}<w:bookmarkEnd w:id="${id}"/>`;

/** The paragraphs and tables of a document in order, also those inside a content control. */
const blocksIn = (parent: Element): Element[] =>
  [...parent.children].flatMap((child) => (child.localName === "p" || child.localName === "tbl" ? [child] : ["sdt", "sdtContent", "customXml", "ins", "smartTag"].includes(child.localName ?? "") ? blocksIn(child) : []));

/** The paragraph of a place, if it still says what it said on the screen. */
function paragraphAt(block: Element, { cell, before, selected, after }: Place): Element | undefined {
  const holder = cell && childrenOf(childrenOf(block, W, "tr")[cell.row] ?? block, W, "tc")[cell.column];
  const paragraph = cell ? holder && childrenOf(holder, W, "p")[cell.paragraph] : block;
  return paragraph?.localName === "p" && textOf(paragraph) === before + selected + after ? paragraph : undefined;
}

const contentOf = (run: Element) => [...run.children].filter(({ localName }) => localName !== "rPr");
/** What a part of a run counts for in the text of its paragraph. */
const partText = (part: Element) => (part.localName === "t" ? (part.textContent ?? "") : part.localName === "tab" ? "\t" : part.localName === "br" || part.localName === "cr" ? "\n" : "");
const runTextOf = (run: Element) => contentOf(run).map(partText).join("");
const textOf = (paragraph: Element) => all(paragraph, W, "r").map(runTextOf).join("");

/** Writes a linked figure at a place in a paragraph, over the words selected there. Returns where its text ends. */
function writeAt(root: Element, paragraph: Element, place: Place, key: string, content: string): number {
  let [start, end] = [place.before.length, place.before.length + place.selected.length];
  const figures = bookmarks(paragraph).map(({ marks }) => ({ marks, from: textBefore(paragraph, marks[0]!, partText), to: textBefore(paragraph, marks.at(-1)!, partText) }));
  const isCovered = ({ from, to }: { from: number; to: number }) => from >= start && to <= end && end > start;
  for (const figure of figures) {
    // Part of a figure can't be replaced, and one figure can't be inside another.
    if (!isCovered(figure) && figure.from < end && figure.to > start) start = end = figure.to;
  }
  // Only now is it certain what gets replaced.
  for (const figure of figures) if (isCovered(figure)) figure.marks.forEach(removeNode);
  const text = textOf(paragraph);
  const [before, after] = [text.slice(0, start), text.slice(end)];
  splitAt(paragraph, start);
  splitAt(paragraph, end);

  let at = 0;
  let previous: Element | undefined;
  let next: Element | undefined;
  const covered: Element[] = [];
  for (const run of all(paragraph, W, "r")) {
    const size = runTextOf(run).length;
    if (size && at + size <= start) previous = run;
    else if (size && at >= end) next ??= run;
    else if (size) covered.push(run);
    at += size;
  }

  const first = covered[0];
  let parent = ((first ?? previous ?? next)?.parentNode as Element | undefined) ?? paragraph;
  let sibling: Element | null = first ?? null;
  if (!first && previous) {
    sibling = nextElement(previous);
    while (sibling?.localName === "bookmarkEnd") sibling = nextElement(sibling);
    // At the end of a hyperlink the figure goes behind it, not in it.
    while (!sibling && parent !== paragraph) {
      sibling = nextElement(parent);
      parent = parent.parentNode as Element;
    }
  } else if (!first && next) {
    sibling = next;
    for (let mark = previousElement(sibling); mark?.localName === "bookmarkStart"; mark = previousElement(sibling)) sibling = mark;
  }

  // A figure that touches a word or a number reads as typed over, and wrong to people too.
  const [lead, tail] = [/[\p{L}\p{N}_.,+-]$/u.test(before) ? " " : "", /^([\p{L}\p{N}_%]|[.,]\d)/u.test(after) ? " " : ""];
  const look = (first ?? previous ?? next) && childOf(first ?? previous ?? next, W, "rPr");
  const add = (xml: string) => insertXml(parent, xml.replace(/^<w:\w+/, `$& ${NS}`), sibling);
  const addRun = (words: string) => {
    const run = add(runXml(words));
    if (look) run.insertBefore(look.cloneNode(true), run.firstChild);
  };
  const id = freeId(root);
  if (lead) addRun(lead);
  add(`<w:bookmarkStart w:id="${id}" w:name="${escape(key)}"/>`);
  addRun(content);
  add(`<w:bookmarkEnd w:id="${id}"/>`);
  if (tail) addRun(tail);
  covered.forEach(removeNode);
  return start + lead.length + content.length;
}

/** Makes sure that no run of the paragraph crosses a place in its text. */
function splitAt(paragraph: Element, offset: number): void {
  let at = 0;
  for (const run of all(paragraph, W, "r")) {
    for (const [index, part] of contentOf(run).entries()) {
      const text = partText(part);
      const inside = offset - at;
      at += text.length;
      if (inside < 0 || inside >= text.length || (inside === 0 && index === 0)) continue;
      const rest = run.cloneNode(true) as Element;
      contentOf(run).slice(inside ? index + 1 : index).forEach(removeNode);
      contentOf(rest).slice(0, index).forEach(removeNode);
      if (inside) {
        writeText(part, text.slice(0, inside));
        writeText(contentOf(rest)[0]!, text.slice(inside));
      }
      run.parentNode!.insertBefore(rest, run.nextSibling);
      return;
    }
  }
}

function writeText(part: Element, text: string): void {
  part.textContent = text;
  part.setAttribute("xml:space", "preserve");
}

function nextElement(element: Element): Element | null {
  const siblings = [...(element.parentNode as Element).children];
  return siblings[siblings.indexOf(element) + 1] ?? null;
}

function previousElement(element: Element): Element | null {
  const siblings = [...(element.parentNode as Element).children];
  return siblings[siblings.indexOf(element) - 1] ?? null;
}

/** The width between the margins, in twentieths of a point. */
function textWidth(root: Element): number {
  const section = all(root, W, "sectPr").at(-1);
  const read = (name: string, attribute: string) => Number(childOf(section, W, name)?.getAttributeNS(W, attribute) ?? NaN);
  const width = read("pgSz", "w") - read("pgMar", "left") - read("pgMar", "right");
  return width > 0 ? width : TEXT_WIDTH;
}
