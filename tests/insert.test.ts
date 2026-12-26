import { readFileSync } from "node:fs";
import { buildDocModel, initWasm, parseDocx, serializeDocx } from "@extend-ai/react-docx";
import { unzipSync, zipSync } from "fflate";
import { beforeAll, expect, test } from "vitest";
import { createDocument, NS, readFigures, W, writeFigures } from "../src/office/document.ts";
import type { Figure } from "../src/office/figures.ts";
import { insertFigure, type Place } from "../src/office/insert.ts";
import { keepLinks } from "../src/office/keep-links.ts";
import { all, childOf, insertXml, isSamePackage, pack, readXml, unpack, writeXml } from "../src/office/package.ts";
import { addSlide, createSlides, insertFigure as insertOnSlide, readFigures as readSlides, writeFigures as writeSlides } from "../src/office/slides.ts";

const blank = (kind: string) => new Uint8Array(readFileSync(new URL(`../public/blank.${kind}`, import.meta.url)));
const PROFIT: Figure = { label: "Profit", content: "1,400.00" };
const TABLE: Figure = { label: "By month", content: [["", "Jan"], ["Cost", "800"]] };
const KEY = "fig_Profit";
const caret = (block: number, before: string, after = "", selected = ""): Place => ({ block, before, selected, after });

/** A document whose body is this XML. */
function documentWith(body: string): Uint8Array {
  const parts = unpack(blank("docx"));
  const root = readXml(parts, "word/document.xml");
  const holder = childOf(root, W, "body")!;
  const section = childOf(holder, W, "sectPr") ?? null;
  for (const child of [...holder.children]) if (child !== section) holder.removeChild(child);
  for (const child of [...insertXml(holder, `<w:body ${NS}>${body}</w:body>`, section).children]) holder.insertBefore(child, section);
  for (const extra of all(root, W, "body")) if (extra !== holder) holder.removeChild(extra);
  writeXml(parts, "word/document.xml", root);
  return pack(parts);
}
const body = (file: Uint8Array) => childOf(readXml(unpack(file), "word/document.xml"), W, "body")!;
const lines = (file: Uint8Array) => all(body(file), W, "p").map((paragraph) => all(paragraph, W, "t").map((text) => text.textContent).join(""));
const order = (file: Uint8Array) => [...body(file).children].map(({ localName }) => localName);
const line = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

beforeAll(async () => {
  await initWasm();
});

test("a figure goes to the caret, keeps the look there, and never touches a word", () => {
  const file = documentWith(`${line("First")}<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Profit was in May.</w:t></w:r></w:p>`);
  const { file: next, end } = insertFigure(file, KEY, PROFIT, caret(1, "Profit was", " in May."));
  expect(lines(next)).toEqual(["First", "Profit was 1,400.00 in May."]);
  expect(end).toBe("Profit was 1,400.00".length);
  expect(readFigures(next)).toEqual([[KEY, "1,400.00"]]);
  expect(all(body(next), W, "b")).toHaveLength(all(body(next), W, "r").length - 1);
  // It is a link like any other, so an update writes to it.
  expect(lines(writeFigures(next, { [KEY]: { label: "Profit", content: "9" } }))[1]).toBe("Profit was 9 in May.");
  expect(lines(insertFigure(file, KEY, PROFIT, caret(1, "Profit ", "was in May.")).file)[1]).toBe("Profit 1,400.00 was in May.");
});

test("a figure replaces the words that are selected", () => {
  const file = documentWith('<w:p><w:r><w:t xml:space="preserve">Profit: 1,3</w:t></w:r><w:r><w:t>00.</w:t></w:r></w:p>');
  const once = insertFigure(file, KEY, PROFIT, caret(0, "Profit: ", ".", "1,300")).file;
  expect(lines(once)).toEqual(["Profit: 1,400.00."]);
  // Over a whole figure it takes its place, and inside one it goes behind it.
  const again = insertFigure(once, "fig_Loss", { label: "Loss", content: "7" }, caret(0, "Profit: ", ".", "1,400.00")).file;
  expect(readFigures(again)).toEqual([["fig_Loss", "7"]]);
  const behind = insertFigure(once, "fig_Loss", { label: "Loss", content: "7" }, caret(0, "Profit: 1,4", "00.00.")).file;
  expect(lines(behind)).toEqual(["Profit: 1,400.00 7."]);
  expect(readFigures(behind)).toEqual([[KEY, "1,400.00"], ["fig_Loss", "7"]]);
});

test("a selection that ends inside a figure leaves the ones before it linked", () => {
  let file = documentWith(line("x  y  z"));
  file = insertFigure(file, "fig_A", { label: "A", content: "100" }, caret(0, "x ", " y  z")).file;
  file = insertFigure(file, "fig_B", { label: "B", content: "200" }, caret(0, "x 100 y ", " z")).file;
  expect(lines(file)).toEqual(["x 100 y 200 z"]);
  const next = insertFigure(file, "fig_C", { label: "C", content: "300" }, caret(0, "x ", "0 z", "100 y 20")).file;
  expect(lines(next)).toEqual(["x 100 y 200 300 z"]);
  expect(readFigures(next)).toEqual([["fig_A", "100"], ["fig_B", "200"], ["fig_C", "300"]]);
});

test("a document that wasn't changed is known as the same, whenever it was written", async () => {
  const file = insertFigure(documentWith(line("Profit: ")), KEY, PROFIT, caret(0, "Profit: ")).file;
  const base = await parseDocx(new Uint8Array(file).buffer);
  const model = await buildDocModel(base);
  const first = keepLinks(new Uint8Array(await serializeDocx(model, base)), file, file);
  const later = zipSync(unzipSync(keepLinks(new Uint8Array(await serializeDocx(model, base)), first, file)), { mtime: "2030-01-01" });
  expect(later).not.toEqual(first);
  expect(isSamePackage(first, later)).toBe(true);
  expect(isSamePackage(first, writeFigures(first, { [KEY]: { label: "Profit", content: "9" } }))).toBe(false);
});

test("figures can stand side by side, before one another and at the start of a line", () => {
  const file = documentWith(line(""));
  const one = insertFigure(file, KEY, PROFIT, caret(0, ""));
  const two = insertFigure(one.file, "fig_Loss", { label: "Loss", content: "7" }, caret(0, "1,400.00"));
  const three = insertFigure(two.file, "fig_Tax", { label: "Tax", content: "3" }, caret(0, "", "1,400.00 7"));
  expect(lines(three.file)).toEqual(["3 1,400.00 7"]);
  expect(readFigures(three.file)).toEqual([["fig_Tax", "3"], [KEY, "1,400.00"], ["fig_Loss", "7"]]);
});

test("the editor and the file count tabs, line breaks and table cells the same way", async () => {
  const cell = (text: string) => `<w:tc><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
  const file = documentWith(
    `<w:sdt><w:sdtContent>${line("In a control")}</w:sdtContent></w:sdt><w:p><w:r><w:t>Profit</w:t><w:tab/><w:t>a</w:t><w:br/><w:t>b</w:t></w:r></w:p><w:tbl><w:tblPr/><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid><w:tr>${cell("Cost")}${cell("Total")}</w:tr></w:tbl>`,
  );
  const { nodes } = await buildDocModel(await parseDocx(new Uint8Array(file).buffer));
  const words = nodes.map((node) => (node.type === "paragraph" ? node.children.map((child) => (child.type === "text" ? child.text : "")).join("") : node.type));
  expect(words).toEqual(["In a control", "Profit\ta\nb", "table"]);
  expect(lines(insertFigure(file, KEY, PROFIT, caret(0, "In a control")).file)[0]).toBe("In a control 1,400.00");
  const tabbed = insertFigure(file, KEY, PROFIT, caret(1, "Profit\t", "a\nb")).file;
  expect(all(body(tabbed), W, "p")[1]!.toString()).toMatch(/<w:tab\/>.*bookmarkStart.*1,400\.00.*bookmarkEnd.*>a<.*<w:br\/>/);
  const inCell = insertFigure(file, KEY, PROFIT, { ...caret(2, "Total"), cell: { row: 0, column: 1, paragraph: 0 } }).file;
  expect(lines(inCell)).toContain("Total 1,400.00");
});

test("a figure at the end of a line keeps its link when the editor drops it", () => {
  const before = insertFigure(documentWith(line("One")), KEY, PROFIT, null).file;
  // Pressing Enter behind the figure makes the editor write the paragraph anew.
  const after = documentWith(`${line("One")}${line("Profit: 1,400.00")}${line("")}`);
  expect(readFigures(keepLinks(after, before, before))).toEqual([[KEY, "1,400.00"]]);
});

test("without a place it can trust, a figure gets a paragraph of its own", () => {
  const file = documentWith(line("One") + line("Two"));
  expect(insertFigure(file, KEY, PROFIT, null).end).toBeNull();
  expect(lines(insertFigure(file, KEY, PROFIT, null).file)).toEqual(["One", "Two", "Profit: 1,400.00"]);
  expect(lines(insertFigure(file, KEY, PROFIT, caret(0, "Something else")).file)).toEqual(["One", "Profit: 1,400.00", "Two"]);
});

test("a table goes below the caret and never joins another one", () => {
  const file = documentWith(line("One") + line("Two"));
  const once = insertFigure(file, "fig_By_month", TABLE, caret(0, "One")).file;
  expect(order(once)).toEqual(["p", "tbl", "p", "sectPr"]);
  expect(readFigures(once)).toEqual([["fig_By_month", TABLE.content]]);
  expect(order(insertFigure(once, "fig_By_month", TABLE, { ...caret(1, "Cost"), cell: { row: 1, column: 0, paragraph: 0 } }).file)).toEqual(["p", "tbl", "p", "tbl", "p", "sectPr"]);
  expect(order(insertFigure(file, "fig_By_month", TABLE, null).file)).toEqual(["p", "p", "tbl", "p", "sectPr"]);
  expect(order(insertFigure(documentWith("<w:p/>"), "fig_By_month", TABLE, caret(0, "")).file)).toEqual(["tbl", "p", "sectPr"]);
});

test("a document without our table style gets lines, and typed-over figures stay on the list", () => {
  const parts = unpack(createDocument(blank("docx"), "Memo", [{ type: "paragraph", text: { figure: "fig_Loss" } }], { fig_Loss: { label: "Loss", content: "7" } }));
  parts["word/styles.xml"] = new TextEncoder().encode(new TextDecoder().decode(parts["word/styles.xml"]).replaceAll("FigureTable", "Other"));
  const root = readXml(parts, "word/document.xml");
  for (const mark of [...all(root, W, "bookmarkStart"), ...all(root, W, "bookmarkEnd")]) mark.parentNode!.removeChild(mark);
  writeXml(parts, "word/document.xml", root);
  const next = insertFigure(pack(parts), "fig_By_month", TABLE, null).file;
  expect(all(body(next), W, "tblBorders")).toHaveLength(1);
  expect(readFigures(next)).toEqual([["fig_By_month", TABLE.content], ["fig_Loss", ""]]);
});

test("a figure takes the free space of a slide, and a new slide when there is none", () => {
  const deck = createSlides(blank("pptx"), "Deck", [{ type: "title", title: "Title", subtitle: "Subtitle" }], {});
  const added = addSlide(deck, 1);
  const body = { id: "3", x: 609600, y: 1524000, width: 10972800, height: 4724400 };
  // The words a new slide asks for make way.
  const one = insertOnSlide(added, 1, KEY, PROFIT, [body]);
  expect(one.at).toBe(1);
  expect(readSlides(one.file)).toEqual([[KEY, "1,400.00"]]);
  expect(JSON.stringify(Object.values(unpack(one.file)).map((part) => new TextDecoder().decode(part)))).not.toContain("Add your points here");
  const full = insertOnSlide(one.file, 1, "fig_By_month", TABLE, [{ ...body, id: "9" }]);
  expect(full.at).toBe(2);
  expect(readSlides(full.file)).toEqual([[KEY, "1,400.00"], ["fig_By_month", TABLE.content]]);
  expect(readSlides(writeSlides(full.file, { [KEY]: { label: "Profit", content: "9" } }))[0]).toEqual([KEY, "9"]);
  const long = { label: "Long", content: Array.from({ length: 12 }, () => ["a"]) };
  expect(() => insertOnSlide(one.file, 1, "fig_Long", long, [])).toThrow("12 rows");
});
