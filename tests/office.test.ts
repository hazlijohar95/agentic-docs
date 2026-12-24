import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { buildDocModel, initWasm as initWord, parseDocx, serializeDocx, updateParagraphText } from "@extend-ai/react-docx";
import { initWasm } from "@extend-ai/react-xlsx/vanilla";
import { strFromU8, strToU8 } from "fflate";
import { beforeAll, expect, test } from "vitest";
import { budgetVsActual } from "../src/jobs/budget-vs-actual.ts";
import type { Publication, Report } from "../src/jobs/job.ts";
import { applyEdit, type Edit, type Engine, setContent } from "../src/lib/workbook.ts";
import { createDocument, readFigures as readDocument, unlinkFigure as unlinkInDocument, writeFigures as writeDocument } from "../src/office/document.ts";
import { compareFigures } from "../src/office/figures.ts";
import { keepLinks } from "../src/office/keep-links.ts";
import { all, pack, readXml, unpack } from "../src/office/package.ts";
import { addSlide, createSlides, deleteSlide, moveSlide, P, readFigures as readSlides, unlinkFigure as unlinkInSlides, writeFigures as writeSlides } from "../src/office/slides.ts";

// None of this needs a browser, so a server can make and refresh the same files.
const blank = (kind: string) => new Uint8Array(readFileSync(new URL(`../public/blank.${kind}`, import.meta.url)));
const bytesOf = (file: Uint8Array) => new Uint8Array(file).buffer;

let engine: Engine;
let workbook: Uint8Array;
let publication: Publication;
let memo: Uint8Array;
let deck: Uint8Array;

const publish = (bytes: Uint8Array): Publication => {
  const opened = engine.Workbook.fromBytes(bytes);
  try {
    opened.calculate();
    return budgetVsActual.publish(budgetVsActual.report(opened)!);
  } finally {
    opened.free();
  }
};
const edit = (...edits: Edit[]) => edits.reduce((bytes, change) => applyEdit(engine, bytes, change), workbook);

beforeAll(async () => {
  engine = await initWasm(readFileSync(new URL("../src/engine/duke_sheets.wasm", import.meta.url)));
  await initWord();
  workbook = applyEdit(engine, blank("xlsx"), budgetVsActual.create);
  for (const command of budgetVsActual.commands) workbook = applyEdit(engine, workbook, command.edit);
  publication = publish(workbook);
  memo = createDocument(blank("docx"), "Memo", publication.document.blocks, publication.figures);
  deck = createSlides(blank("pptx"), "Slides", publication.slides.slides, publication.figures);
  if (process.env.KEEP_OFFICE_FILES) {
    mkdirSync(process.env.KEEP_OFFICE_FILES, { recursive: true });
    writeFileSync(`${process.env.KEEP_OFFICE_FILES}/memo.docx`, memo);
    writeFileSync(`${process.env.KEEP_OFFICE_FILES}/slides.pptx`, deck);
  }
});

test("a new memo and new slides show what the workbook says", () => {
  const [document, slides] = [readDocument(memo), readSlides(deck)];
  expect(document.length).toBeGreaterThan(5);
  expect(slides.length).toBeGreaterThan(5);
  expect(compareFigures(document, publication.figures)).toEqual([]);
  expect(compareFigures(slides, publication.figures)).toEqual([]);
});

test("a change in the workbook is found in both files and refreshed", () => {
  const changed = publish(edit(setContent("Actuals", 1, 3, 1), setContent("Inputs", 4, 1, 1), setContent("Inputs", 5, 1, 0)));
  for (const [file, read, write] of [[memo, readDocument, writeDocument], [deck, readSlides, writeSlides]] as const) {
    const differences = compareFigures(read(file), changed.figures);
    expect(differences.map(({ key }) => key)).toContain("fig_operating_profit_actual");
    const refreshed = write(file, changed.figures);
    expect(compareFigures(read(refreshed), changed.figures)).toEqual([]);
    // And back again, so tables and charts grow and shrink.
    expect(compareFigures(read(write(refreshed, publication.figures)), publication.figures)).toEqual([]);
  }
});

test("a figure the workbook no longer has keeps its text and is reported", () => {
  const { fig_operating_profit_actual: gone, ...rest } = publication.figures;
  expect(compareFigures(readDocument(writeDocument(memo, rest)), rest)).toMatchObject([{ key: "fig_operating_profit_actual", before: gone!.content, after: null }]);
});

test("links survive editing in the Word editor, and a figure someone typed over is found", async () => {
  const source = await parseDocx(bytesOf(memo));
  let model = await buildDocModel(source);
  const index = model.nodes.findIndex((node) => node.type === "paragraph" && textOf(node).startsWith("Operating profit: "));
  const node = model.nodes[index]!;
  const { content } = publication.figures.fig_operating_profit_actual!;
  // One change at a time, as typing does.
  model = updateParagraphText(model, index, `For the quarter, ${textOf(node)}`);
  model = updateParagraphText(model, index, `${textOf(model.nodes[index]!)} See below.`);
  const edited = new Uint8Array(await serializeDocx(model, source));
  expect(compareFigures(readDocument(edited), publication.figures)).toEqual([]);

  model = updateParagraphText(model, index, textOf(model.nodes[index]!).replace(String(content), "999"));
  const wrong = new Uint8Array(await serializeDocx(model, source));
  expect(compareFigures(readDocument(wrong), publication.figures)).toMatchObject([{ key: "fig_operating_profit_actual", before: "", after: content }]);
  // An update leaves the typed text alone and keeps reporting it.
  const refreshed = writeDocument(wrong, publication.figures);
  expect(textIn(refreshed)).toContain("Operating profit: 999. That is");
  expect(compareFigures(readDocument(refreshed), publication.figures)).toHaveLength(1);
  expect(compareFigures(readDocument(unlinkInDocument(refreshed, "fig_operating_profit_actual")), publication.figures)).toEqual([]);
});

test("links the Word editor drops when formatting changes are put back", async () => {
  const source = await parseDocx(bytesOf(memo));
  const opened = await buildDocModel(source);
  const index = opened.nodes.findIndex((node) => node.type === "paragraph" && textOf(node).startsWith("Operating profit: "));
  // This is what every formatting command of the editor does to a paragraph or table.
  const formatted = { ...opened, nodes: opened.nodes.map((node) => ({ ...node, sourceXml: undefined })) };
  const save = async (model: typeof opened) => new Uint8Array(await serializeDocx(model, source));
  const lost = await save(formatted);
  expect(readDocument(lost).filter(([, content]) => content !== "")).toEqual([]);

  const kept = keepLinks(lost, memo, memo);
  expect(readDocument(kept)).toEqual(readDocument(memo));
  const next = publish(edit(setContent("Actuals", 1, 3, 1))).figures;
  expect(compareFigures(readDocument(writeDocument(kept, next)), next)).toEqual([]);
  expect(keepLinks(memo, memo, memo)).toBe(memo);

  // Typing around the figure keeps its link, also when the editor has none any more.
  const line = textOf(formatted.nodes[index]!);
  const typed = updateParagraphText(formatted, index, `${line} See below.`);
  const longer = keepLinks(await save(typed), kept, memo);
  expect(compareFigures(readDocument(longer), publication.figures)).toEqual([]);
  // Typing over it is reported, and undo brings the link back.
  const over = keepLinks(await save(updateParagraphText(typed, index, `${line.replace("107,100", "999,100")} See below.`)), longer, memo);
  expect(compareFigures(readDocument(over), publication.figures)).toMatchObject([{ key: "fig_operating_profit_actual", before: "" }]);
  // Deleting the paragraph takes its links with it.
  const without = keepLinks(await save({ ...formatted, nodes: formatted.nodes.filter((_, at) => at !== index) }), kept, memo);
  expect(readDocument(without).map(([key]) => key)).not.toContain("fig_operating_profit_actual");
  expect(compareFigures(readDocument(without), publication.figures)).toEqual([]);
  // A link that Word had deleted is not on purpose, so editing here doesn't make it go unnoticed.
  const parts = unpack(memo);
  const lostInWord = pack({ ...parts, "word/document.xml": strToU8(strFromU8(parts["word/document.xml"]!).replace(/<w:bookmark(Start|End) w:id="7"[^>]*>/g, "")) });
  const [lostKey] = readDocument(lostInWord).filter(([, content]) => content === "").map(([key]) => key);
  expect(lostKey).toBeDefined();
  expect(readDocument(keepLinks(await save(formatted), lostInWord, lostInWord))).toContainEqual([lostKey, ""]);
  expect(readDocument(unlinkInDocument(lostInWord, lostKey!)).map(([key]) => key)).not.toContain(lostKey);
  expect(readDocument(keepLinks(lost, without, memo))).toEqual(readDocument(memo));
});

test("a figure that was only partly typed over is never written into", () => {
  const text = "107,100";
  expect(textIn(memo)).toContain(`Operating profit: ${text}. That is`);
  const link = new RegExp(`(<w:bookmarkStart[^>]*fig_operating_profit_actual"/>)<w:r><w:t[^>]*>${text}</w:t></w:r>(<w:bookmarkEnd[^>]*/>)`);
  const run = (words: string) => `<w:r><w:t xml:space="preserve">${words}</w:t></w:r>`;
  const change = (replacement: string) => {
    const parts = unpack(memo);
    const xml = strFromU8(parts["word/document.xml"]!);
    expect(xml).toMatch(link);
    return pack({ ...parts, "word/document.xml": strToU8(xml.replace(link, replacement)) });
  };
  const next = { ...publication.figures, fig_operating_profit_actual: { label: "Operating profit", content: "5" } };
  for (const [file, shown] of [
    [change(`${run("999")}$1${run(",100")}$2`), "999,100"],
    [change(`$1${run("107,1")}$2${run("99")}`), "107,199"],
    [change(`$1${run("107")}$2${run(".5")}`), "107.5"],
    [change(`${run("-")}$1${run(text)}$2`), `-${text}`],
    // Changes inside the link are simply out of date.
    [change(`$1${run("107,999")}$2`), "5"],
  ] as const) {
    expect(textIn(writeDocument(file, next))).toContain(`Operating profit: ${shown}. That is`);
  }
});

test("someone can keep their own words instead of the workbook's", () => {
  const mine = publish(edit(setContent("Actuals", 1, 3, 1))).figures;
  for (const [file, read, unlink] of [[memo, readDocument, unlinkInDocument], [deck, readSlides, unlinkInSlides]] as const) {
    const differences = compareFigures(read(file), mine);
    const kept = differences.reduce((bytes, { key }) => unlink(bytes, key), file);
    expect(compareFigures(read(kept), mine)).toEqual([]);
    expect(read(kept)).toHaveLength(read(file).length - differences.length);
  }
});

test("the same figure in two places is compared and refreshed in both", () => {
  const twice = publication.slides.slides.slice(0, 1).flatMap((slide) => [slide, slide]);
  const file = createSlides(blank("pptx"), "Twice", twice, publication.figures);
  const next = { ...publication.figures, fig_scope: { label: "Company and period", content: "Other company, Q2" } };
  expect(compareFigures(readSlides(file), next)).toHaveLength(2);
  expect(compareFigures(readSlides(writeSlides(file, next)), next)).toEqual([]);
});

test("text from a workbook can't break a file", () => {
  const awkward = `<b>&"quotes"</b> \u0001 😀`;
  const report: Report = {
    title: "Budget vs actual",
    basis: budgetVsActual.basis.words,
    company: awkward,
    period: "Q1",
    currency: "USD",
    totals: [{ label: "Operating profit", actual: 1, base: 0, variance: 1 }],
    lines: Array.from({ length: 30 }, (_, row) => ({ label: `${awkward} ${row}`, actual: row, base: 0, variance: row - 15, flagged: true, comment: awkward, cell: { sheet: "x", row, col: 0 }, commentCell: { sheet: "x", row, col: 1 } })),
  };
  const { figures, document, slides } = budgetVsActual.publish(report);
  const written = new Map(readDocument(createDocument(blank("docx"), awkward, document.blocks, figures)));
  expect(written.get("fig_scope")).toBe(`<b>&"quotes"</b>  😀, Q1`);
  const shown = new Map(readSlides(createSlides(blank("pptx"), awkward, slides.slides, figures)));
  expect(shown.get("fig_marked_top")).toHaveLength(10);
  expect(shown.get("fig_marked_top")!.at(-1)).toEqual(["22 more in the workbook", "", "", "", ""]);
  expect(shown.get("fig_variances")).toHaveLength(13);
});

test("slides can be added, moved and deleted without leaving parts behind", () => {
  const count = (bytes: Uint8Array) => all(readXml(unpack(bytes), "ppt/presentation.xml"), P, "sldId").length;
  const chart = (bytes: Uint8Array) => Object.keys(unpack(bytes)).filter((name) => /charts|embeddings/.test(name));
  expect(count(addSlide(deck, 1))).toBe(5);
  const moved = moveSlide(deck, 2, 0);
  expect(readSlides(deck).map(([key]) => key).slice(0, 2)).toEqual(["fig_scope", "fig_headline"]);
  expect(readSlides(moved).map(([key]) => key).slice(0, 3)).toEqual(["fig_variances_note", "fig_variances", "fig_scope"]);
  expect(chart(deck)).toHaveLength(3);
  const deleted = deleteSlide(moved, 0);
  expect(count(deleted)).toBe(3);
  expect(chart(deleted)).toEqual([]);
  expect(readSlides(deleted).map(([key]) => key)).not.toContain("fig_variances");
});

const textOf = (node: { type: string; children?: { type: string; text?: string }[] }) => (node.children ?? []).map((child) => child.text ?? "").join("");
const textIn = (file: Uint8Array) => all(readXml(unpack(file), "word/document.xml"), "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "p").map((paragraph) => paragraph.textContent).join("\n");
