import { DOMParser, type Element, XMLSerializer } from "@xmldom/xmldom";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";

export type { Element } from "@xmldom/xmldom";

/** A Word or PowerPoint file is a zip of XML parts. Everything in this folder works on those, so it runs in Node too. */
export type Parts = Record<string, Uint8Array>;

const RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships";
const CONTENT_TYPES = "http://schemas.openxmlformats.org/package/2006/content-types";
export const OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

export const unpack = (bytes: Uint8Array): Parts => unzipSync(bytes);
/** Pictures and video are compressed already, and trying again takes most of the time in a large file. */
export const pack = (parts: Parts): Uint8Array =>
  zipSync(Object.fromEntries(Object.entries(parts).map(([name, part]) => [name, [part, { level: /\.(png|jpe?g|gif|mp4|m4a|mp3|mov|xlsx)$/i.test(name) ? 0 : 6 }]])));

/** Whether two files hold the same. Their bytes can differ even then, because a package has the time it was made in it. */
export function isSamePackage(a: Uint8Array, b: Uint8Array): boolean {
  if (a === b) return true;
  const [one, other] = [unpack(a), unpack(b)];
  const names = Object.keys(one);
  return names.length === Object.keys(other).length && names.every((name) => {
    const [part, same] = [one[name]!, other[name]];
    return part.length === same?.length && part.every((byte, index) => byte === same[index]);
  });
}

export function readXml(parts: Parts, name: string): Element {
  const part = parts[name];
  if (!part) throw new Error(`The file has no ${name}.`);
  return parseXml(strFromU8(part));
}

export function parseXml(xml: string): Element {
  const root = new DOMParser({ onError: (level, message) => {
    if (level !== "warning") throw new Error(`The file has damaged content: ${message}`);
  } }).parseFromString(xml, "text/xml").documentElement;
  if (!root) throw new Error("The file has an empty part.");
  return root;
}

export function writeXml(parts: Parts, name: string, root: Element | string): void {
  const xml = typeof root === "string" ? root : new XMLSerializer().serializeToString(root);
  parts[name] = strToU8(xml.startsWith("<?xml") ? xml : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${xml}`);
}

/** Text for use inside XML. Characters XML can't hold at all are dropped, because one of them makes a file unreadable. */
export const escape = (text: string) =>
  text
    .replace(/[^\t\n\r\u0020-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/gu, "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");

/** Every element with this name below `root`, in order, as a list that stays the same while the tree changes. */
export const all = (root: Element, namespace: string, name: string): Element[] => [...root.getElementsByTagNameNS(namespace, name)];
export const childrenOf = (parent: Element, namespace: string, name: string): Element[] =>
  [...parent.children].filter((child) => child.namespaceURI === namespace && child.localName === name);
export const childOf = (parent: Element | undefined, namespace: string, name: string): Element | undefined =>
  parent && childrenOf(parent, namespace, name)[0];

export const removeNode = (element: Element) => void element.parentNode?.removeChild(element);

/** Adds XML text as the last child of `parent`, or before `before`. The text has to declare its own namespaces. */
export function insertXml(parent: Element, xml: string, before: Element | null = null): Element {
  const added = parent.ownerDocument!.importNode(parseXml(xml), true);
  parent.insertBefore(added, before);
  return added;
}

const relationshipsOf = (part: string) => part.replace(/([^/]*)$/, "_rels/$1.rels");

export interface Relationship {
  id: string;
  type: string;
  /** The part it points to, from the top of the package. */
  target: string;
}

/** What a part points to inside the file. Links to websites are left out. */
export function readRelationships(parts: Parts, part: string): Relationship[] {
  const name = relationshipsOf(part);
  if (!parts[name]) return [];
  return all(readXml(parts, name), RELATIONSHIPS, "Relationship")
    .filter((element) => element.getAttribute("TargetMode") !== "External")
    .map((element) => ({
      id: element.getAttribute("Id") ?? "",
      type: element.getAttribute("Type") ?? "",
      target: decodeURI(new URL(element.getAttribute("Target") ?? "", `file:///${part}`).pathname.slice(1)),
    }));
}

/** Connects two parts and returns the id that the first one uses for the second. */
export function relate(parts: Parts, from: string, type: string, to: string): string {
  const name = relationshipsOf(from);
  if (!parts[name]) writeXml(parts, name, `<Relationships xmlns="${RELATIONSHIPS}"/>`);
  const root = readXml(parts, name);
  const used = new Set(all(root, RELATIONSHIPS, "Relationship").map((element) => element.getAttribute("Id")));
  let number = used.size + 1;
  while (used.has(`rId${number}`)) number += 1;
  insertXml(root, `<Relationship xmlns="${RELATIONSHIPS}" Id="rId${number}" Type="${OFFICE}/${type}" Target="/${to}"/>`);
  writeXml(parts, name, root);
  return `rId${number}`;
}

export function removeRelationship(parts: Parts, from: string, id: string): void {
  const name = relationshipsOf(from);
  const root = readXml(parts, name);
  for (const element of all(root, RELATIONSHIPS, "Relationship")) if (element.getAttribute("Id") === id) removeNode(element);
  writeXml(parts, name, root);
}

/** Adds a part under the first free number: `ppt/slides/slide#.xml` becomes `ppt/slides/slide4.xml`. */
export function addPart(parts: Parts, pattern: string, contentType: string, content: string | Uint8Array): string {
  let number = 1;
  while (parts[pattern.replace("#", String(number))]) number += 1;
  const name = pattern.replace("#", String(number));
  if (typeof content === "string") writeXml(parts, name, content);
  else parts[name] = content;
  const types = readXml(parts, "[Content_Types].xml");
  insertXml(types, `<Override xmlns="${CONTENT_TYPES}" PartName="/${name}" ContentType="${contentType}"/>`);
  writeXml(parts, "[Content_Types].xml", types);
  return name;
}

/** Drops every part that nothing in the file points to any more. */
export function prune(parts: Parts): void {
  const kept = new Set<string>(["[Content_Types].xml", "_rels/.rels"]);
  const visit = (part: string) => {
    if (part && kept.has(part)) return;
    kept.add(part);
    kept.add(relationshipsOf(part));
    for (const { target } of readRelationships(parts, part)) visit(target);
  };
  visit("");
  for (const name of Object.keys(parts)) if (!kept.has(name)) delete parts[name];
  const types = readXml(parts, "[Content_Types].xml");
  for (const element of all(types, CONTENT_TYPES, "Override")) {
    if (!parts[(element.getAttribute("PartName") ?? "").slice(1)]) removeNode(element);
  }
  writeXml(parts, "[Content_Types].xml", types);
}

/** Gives a file made from a template its own title and date. */
export function describe(parts: Parts, title: string): void {
  if (!parts["docProps/core.xml"]) return;
  const now = new Date().toISOString().replace(/\.\d+Z$/, "Z");
  const root = readXml(parts, "docProps/core.xml");
  for (const name of ["created", "modified"]) for (const element of all(root, "http://purl.org/dc/terms/", name)) element.textContent = now;
  for (const element of all(root, "http://purl.org/dc/elements/1.1/", "title")) element.textContent = title;
  writeXml(parts, "docProps/core.xml", root);
}
