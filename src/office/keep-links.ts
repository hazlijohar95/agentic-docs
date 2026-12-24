import { bookmarks, documentPart, linkedKeys, NS, readExpected, runText, tables, W, without, writeExpected } from "./document.ts";
import { all, childOf, childrenOf, type Element, insertXml, pack, readXml, removeNode, unpack, writeXml } from "./package.ts";

/** Text of a document in one string, with where each paragraph starts. */
interface Flat {
  root: Element;
  text: string;
  paragraphs: { element: Element; start: number; text: string }[];
}

interface Link {
  key: string;
  start: number;
  end: number;
  paragraph: Flat["paragraphs"][number];
}

/**
 * Puts back the links that an editor lost. The Word editor writes a paragraph or table anew when its formatting changes,
 * without the bookmarks and the title that link it to a workbook, and the figure would then go stale without a word.
 *
 * `last` is the file as it was before the latest change. A link goes back to where its text is now. If that text was
 * changed at the same time, the link is left empty, which reads as typed over; if its paragraph is gone, so is the link.
 * `opened` is an older version that brings back links for text that returned with undo.
 */
export function keepLinks(bytes: Uint8Array, last: Uint8Array, opened: Uint8Array): Uint8Array {
  const parts = unpack(bytes);
  const name = documentPart(parts);
  const after = flatten(readXml(parts, name));
  const before = unpack(last);
  const older = unpack(opened);
  const recent = flatten(readXml(before, documentPart(before)));
  const first = flatten(readXml(older, documentPart(older)));
  // A figure deleted here is gone on purpose. One that Word had lost before stays on the list, so it is still reported.
  const lost = without(readExpected(before), linkedKeys(recent.root));
  const restored = [keepText(after, recent, true), keepTables(after, recent, true), keepText(after, first, false), keepTables(after, first, false)];
  const expected = [...linkedKeys(after.root), ...lost];
  const listed = readExpected(before).length > 0 && [...readExpected(parts)].sort().join() !== [...expected].sort().join();
  if (!restored.some(Boolean) && !listed) return bytes;
  writeXml(parts, name, after.root);
  if (listed) writeExpected(parts, expected);
  return pack(parts);
}

function flatten(root: Element): Flat {
  let text = "";
  const paragraphs = all(root, W, "p").map((element) => {
    const paragraph = { element, start: text.length, text: textOf(element) };
    text += `${paragraph.text}\n`;
    return paragraph;
  });
  return { root, text, paragraphs };
}

const textOf = (element: Element) => all(element, W, "r").map(runText).join("");

function linksIn({ root, paragraphs }: Flat): Link[] {
  const byElement = new Map(paragraphs.map((paragraph) => [paragraph.element, paragraph]));
  return bookmarks(root).flatMap(({ key, runs, marks }) => {
    let holder = marks[0]!.parentNode as Element | null;
    while (holder && !byElement.has(holder)) holder = holder.parentNode as Element | null;
    if (!holder) return [];
    const paragraph = byElement.get(holder)!;
    const start = paragraph.start + textBefore(holder, marks[0]!);
    return [{ key, start, end: start + runs.map(runText).join("").length, paragraph }];
  });
}

/** How much text of a paragraph comes before a mark in it. */
function textBefore(paragraph: Element, mark: Element): number {
  let length = 0;
  for (const element of [...paragraph.getElementsByTagName("*")]) {
    if (element === mark) break;
    if (element.namespaceURI === W && element.localName === "t") length += (element.textContent ?? "").length;
  }
  return length;
}

function keepText(after: Flat, before: Flat, isLast: boolean): boolean {
  const now = isLast ? mapping(before.text, after.text) : null;
  const present = linksIn(after);
  // Of copies with the same key, the ones that are still in their place come first.
  const inPlace = (link: Link) => {
    const start = now?.(link.start, link.end) ?? null;
    return start !== null && present.some((other) => other.key === link.key && other.start === start);
  };
  const links = linksIn(before);
  const missing = withoutThose([...links.filter(inPlace), ...links.filter((link) => !inPlace(link))], present.map(({ key }) => key));
  if (!missing.length) return false;
  let restored = false;
  for (const link of missing) {
    const inside = link.start - link.paragraph.start;
    const length = link.end - link.start;
    const start = now?.(link.start, link.end) ?? null;
    const same = start === null ? after.paragraphs.find(({ element, text }) => text === link.paragraph.text && !hasLink(element, link.key)) : undefined;
    const place = start ?? (same ? same.start + inside : null);
    if (place !== null) restored = insertLink(after, link.key, place, length) || restored;
    else if (now) {
      // What stood there was changed too. The paragraph is still there if some of its text around the change is.
      const { from, to } = now.changed;
      const kept = from > link.paragraph.start || to < link.paragraph.start + link.paragraph.text.length;
      if (kept) restored = insertLink(after, link.key, from, 0) || restored;
    }
  }
  return restored;
}

const hasLink = (element: Element, key: string) => all(element, W, "bookmarkStart").some((mark) => mark.getAttributeNS(W, "name") === key);

/** The links whose key comes up less often now. The first ones count as still there. */
function withoutThose<T extends { key: string }>(links: T[], present: string[]): T[] {
  const left = [...present];
  return links.filter(({ key }) => {
    const index = left.indexOf(key);
    if (index >= 0) left.splice(index, 1);
    return index < 0;
  });
}

/** Where a stretch of the old text is in the new one, or null if it lies in the part that changed. */
function mapping(before: string, after: string) {
  const most = Math.min(before.length, after.length);
  let prefix = 0;
  while (prefix < most && before[prefix] === after[prefix]) prefix += 1;
  let suffix = 0;
  while (suffix < most - prefix && before[before.length - 1 - suffix] === after[after.length - 1 - suffix]) suffix += 1;
  const find = (start: number, end: number): number | null => {
    if (end <= prefix) return start;
    if (start >= before.length - suffix) return start + after.length - before.length;
    return null;
  };
  return Object.assign(find, { changed: { from: prefix, to: before.length - suffix } });
}

function insertLink({ root, paragraphs }: Flat, key: string, start: number, length: number): boolean {
  const paragraph = paragraphs.findLast((paragraph) => paragraph.start <= start);
  if (!paragraph || start + length > paragraph.start + paragraph.text.length) return false;
  const from = start - paragraph.start;
  splitAt(paragraph.element, from);
  splitAt(paragraph.element, from + length);

  let at = 0;
  const covered: Element[] = [];
  let next: Element | null = null;
  for (const run of all(paragraph.element, W, "r")) {
    const size = runText(run).length;
    if (size && at >= from && at + size <= from + length) covered.push(run);
    else if (!next && at >= from + length) next = run;
    at += size;
  }
  const first = covered[0] ?? next;
  const parent = (first?.parentNode as Element | undefined) ?? paragraph.element;
  // The two marks have to stand side by side, not one inside a hyperlink and one outside.
  if (covered.some((run) => run.parentNode !== parent)) return false;
  const id = 1 + Math.max(0, ...all(root, W, "bookmarkStart").map((mark) => Number(mark.getAttributeNS(W, "id")) || 0));
  const behind = (covered.at(-1)?.nextSibling ?? first ?? null) as Element | null;
  insertXml(parent, `<w:bookmarkStart ${NS} w:id="${id}" w:name="${key}"/>`, first ?? null);
  insertXml(parent, `<w:bookmarkEnd ${NS} w:id="${id}"/>`, behind);
  return true;
}

/** Makes sure that no run of the paragraph crosses a place in its text. */
function splitAt(paragraph: Element, offset: number): void {
  let at = 0;
  for (const run of all(paragraph, W, "r")) {
    const size = runText(run).length;
    if (offset > at && offset < at + size) {
      const rest = run.cloneNode(true) as Element;
      keepPart(run, 0, offset - at);
      keepPart(rest, offset - at, size);
      run.parentNode!.insertBefore(rest, run.nextSibling);
      return;
    }
    at += size;
  }
}

function keepPart(run: Element, from: number, to: number): void {
  let at = 0;
  for (const child of [...run.children]) {
    if (child.localName === "rPr") continue;
    const text = child.localName === "t" ? (child.textContent ?? "") : "";
    const kept = text.slice(Math.max(0, from - at), Math.max(0, to - at));
    // A tab or line break goes with the text behind it.
    if (text ? !kept : at < from || at >= to) removeNode(child);
    else if (text) {
      child.textContent = kept;
      child.setAttribute("xml:space", "preserve");
    }
    at += text.length;
  }
}

function keepTables({ root }: Flat, before: Flat, isLast: boolean): boolean {
  const missing = withoutThose(
    tables(before.root).map(([key, table]) => ({ key, table })),
    tables(root).map(([key]) => key),
  );
  if (!missing.length) return false;
  const linked = new Set(tables(root).map(([, table]) => table));
  const [old, now] = [all(before.root, W, "tbl"), all(root, W, "tbl")];
  const rows = (table: Element) => childrenOf(table, W, "tr").map(textOf);
  let restored = false;
  for (const { key, table } of missing) {
    const [content, heading] = [rows(table).join("\n"), rows(table)[0]];
    const free = now.filter((table) => !linked.has(table));
    const place = old.length === now.length ? now[old.indexOf(table)] : undefined;
    const found =
      free.find((table) => rows(table).join("\n") === content) ??
      (isLast ? (free.find((table) => table === place) ?? free.find((table) => rows(table)[0] === heading)) : undefined);
    if (!found) continue;
    const properties = childOf(found, W, "tblPr") ?? insertXml(found, `<w:tblPr ${NS}/>`, found.children[0] ?? null);
    insertXml(properties, `<w:tblCaption ${NS} w:val="${key}"/>`, childOf(properties, W, "tblDescription") ?? childOf(properties, W, "tblPrChange") ?? null);
    linked.add(found);
    restored = true;
  }
  return restored;
}
