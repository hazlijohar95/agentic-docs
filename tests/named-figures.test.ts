import { readFileSync } from "node:fs";
import { initWasm } from "@extend-ai/react-xlsx/vanilla";
import { strFromU8, strToU8 } from "fflate";
import { beforeAll, expect, test } from "vitest";
import { budgetVsActual } from "../src/jobs/budget-vs-actual.ts";
import { publishOpen, publishWorkbook, refuseName } from "../src/jobs/publish.ts";
import { addressOfCells, keyOf, labelOf, parseCells, readNamedFigures, suggestLabel } from "../src/lib/named-figures.ts";
import { applyEdit, type Edit, type Engine, setContent, type Workbook, write } from "../src/lib/workbook.ts";
import { createDocument, readFigures as readDocument } from "../src/office/document.ts";
import type { Figures } from "../src/office/figures.ts";
import { setName } from "../src/office/names.ts";
import { pack, unpack } from "../src/office/package.ts";
import { refreshFigures } from "../src/office/refresh.ts";
import { createSlides, readFigures as readSlides } from "../src/office/slides.ts";

const blank = (kind: string) => new Uint8Array(readFileSync(new URL(`../public/blank.${kind}`, import.meta.url)));
const MONEY = { numberFormat: { formatString: "#,##0.00" } };
const SHEET = "Q1 'north'";

let engine: Engine;
/** A plain workbook that no job knows. */
let sales: Uint8Array;

const name = (bytes: Uint8Array, ...names: [label: string, cells: string][]) => names.reduce((file, [label, cells]) => setName(file, keyOf(label)!, parseCells(cells)!), bytes);
function opened<T>(bytes: Uint8Array, use: (workbook: Workbook) => T): T {
  const workbook = engine.Workbook.fromBytes(bytes);
  try {
    workbook.calculate();
    return use(workbook);
  } finally {
    workbook.free();
  }
}
const cell = (address: string) => `'Q1 ''north'''!${address}`;

beforeAll(async () => {
  engine = await initWasm(readFileSync(new URL("../src/engine/duke_sheets.wasm", import.meta.url)));
  const fill: Edit = (workbook) => {
    workbook.addSheet(SHEET);
    const sheet = workbook.getSheetByName(SHEET);
    ["", "Jan", "Feb"].forEach((text, col) => write(sheet, 0, col, text));
    [["Revenue", 1200, 1500.5], ["Cost", 800, 900]].forEach((row, index) => row.forEach((value, col) => write(sheet, index + 1, col, value, typeof value === "number" ? MONEY : undefined)));
    write(sheet, 3, 0, "Profit");
    write(sheet, 3, 1, "=B2-B3", MONEY);
    write(sheet, 3, 2, "=C2-C3", MONEY);
    write(sheet, 5, 0, "Broken");
    write(sheet, 5, 1, "=1/0");
  };
  sales = applyEdit(engine, blank("xlsx"), fill);
});

test("names become keys that Word and Excel accept, and read back as they were typed", () => {
  for (const [label, key] of [["Gross margin %", "fig_Gross_margin"], ["EBITDA", "fig_EBITDA"], ["  P&L 2026 ", "fig_P_L_2026"], ["Résultat net", "fig_Résultat_net"], ["利益", "fig_利益"]] as const) expect(keyOf(label)).toBe(key);
  expect(labelOf(keyOf("Gross margin %")!)).toBe("Gross margin");
  expect(keyOf("x".repeat(80))).toHaveLength(40);
  expect([keyOf(""), keyOf("%"), keyOf("___")]).toEqual([null, null, null]);
});

test("reads cells the ways Excel writes them", () => {
  expect(parseCells("Sales!$B$4")).toEqual({ sheet: "Sales", start: { row: 3, col: 1 }, end: { row: 3, col: 1 } });
  expect(parseCells("='It''s'!D9:$A$1")).toEqual({ sheet: "It's", start: { row: 0, col: 0 }, end: { row: 8, col: 3 } });
  expect(addressOfCells(parseCells("Sales!AA10:AB12")!)).toBe("Sales!AA10:AB12");
  for (const other of ["42", "Sales!$A:$A", "Sales!#REF!", "Sales!A1,Sales!B2", "OFFSET(Sales!A1,1,1)", "B4", ""]) expect(parseCells(other)).toBeNull();
});

test("any workbook can fill a memo and slides, and update them when a number changes", () => {
  const file = name(sales, ["Profit Jan", cell("B4")], ["By month", cell("A1:C4")]);
  const { publication, warnings } = publishWorkbook(engine, file, "North.xlsx");
  expect(warnings).toEqual([]);
  expect(publication.figures).toEqual({
    fig_By_month: { label: "By month", content: [["", "Jan", "Feb"], ["Revenue", "1,200.00", "1,500.50"], ["Cost", "800.00", "900.00"], ["Profit", "400.00", "600.50"]] },
    fig_Profit_Jan: { label: "Profit Jan", content: "400.00" },
  });
  expect(publication.document.fileName).toBe("North memo.docx");

  const changed = publishWorkbook(engine, applyEdit(engine, file, setContent(SHEET, 1, 1, 2200)), "North.xlsx").publication.figures;
  const memo = createDocument(blank("docx"), "North", publication.document.blocks, publication.figures);
  const deck = createSlides(blank("pptx"), "North", publication.slides.slides, publication.figures);
  for (const [format, bytes, read] of [["docx", memo, readDocument], ["pptx", deck, readSlides]] as const) {
    expect(Object.fromEntries(read(bytes))).toEqual(contentsOf(publication.figures));
    const { file, linked, changes } = refreshFigures(format, bytes, changed);
    expect(linked).toBe(2);
    expect(changes.map(({ status }) => status)).toEqual(["outdated", "outdated"]);
    expect(Object.fromEntries(read(file))).toMatchObject({ fig_Profit_Jan: "1,400.00" });
    expect(Object.fromEntries(read(file))).toEqual(contentsOf(changed));
  }
});
const contentsOf = (figures: Figures) => Object.fromEntries(Object.entries(figures).map(([key, { content }]) => [key, content]));

test("a figure that can't be relied on is left out with a warning, and never written", () => {
  const file = name(sales, ["Profit", cell("B4")], ["Ratio", cell("B6")], ["Nothing", cell("H9")], ["Gone", "Old!A1"], ["Huge", cell("A1:C900")]);
  const { publication, warnings } = publishWorkbook(engine, file, "North.xlsx");
  expect(Object.keys(publication.figures)).toEqual(["fig_Profit"]);
  const reasons = warnings.filter(({ code }) => code === "figure_left_out").map(({ message }) => message).join("\n");
  for (const reason of [`${SHEET}!B6 has the error #DIV/0!`, "is empty", "no sheet called Old", "up to 500 rows"]) expect(reasons).toContain(reason);
  // Nothing else is left to write.
  expect(() => publishWorkbook(engine, name(sales, ["Ratio", cell("B6")]), "North.xlsx")).toThrow("#DIV/0!");
  expect(() => publishWorkbook(engine, sales, "North.xlsx")).toThrow("no figures yet");
});

test("naming changes only the list of names", () => {
  const other = strToU8("macro");
  const file = pack({ ...unpack(sales), "xl/vbaProject.bin": other });
  const [before, after] = [unpack(file), unpack(name(file, ["Profit", cell("B4")]))];
  expect(Object.keys(after).sort()).toEqual(Object.keys(before).sort());
  for (const part of Object.keys(before)) if (part !== "xl/workbook.xml") expect(after[part]).toEqual(before[part]);
  // The order of these elements is fixed, or Excel calls the file damaged.
  expect(strFromU8(after["xl/workbook.xml"]!)).toMatch(/<\/sheets><definedNames[^>]*><definedName[^>]*name="fig_Profit"[^>]*>'Q1 ''north'''!\$B\$4<\/definedName><\/definedNames><calcPr/);
});

test("a name can move to other cells, whatever its case, and be removed", () => {
  const file = name(sales, ["Profit", cell("B4")], ["Costs", cell("B3")], ["PROFIT", cell("C4")]);
  expect(opened(file, readNamedFigures).map(({ key, content }) => [key, content])).toEqual([["fig_Costs", "800.00"], ["fig_PROFIT", "600.50"]]);
  const removed = setName(setName(file, "fig_profit", null), "fig_Costs", null);
  expect(opened(removed, readNamedFigures)).toEqual([]);
  expect(strFromU8(unpack(removed)["xl/workbook.xml"]!)).not.toContain("definedNames");
});

test("names that aren't figures and names of one sheet are left alone", () => {
  const xml = (parts: ReturnType<typeof unpack>) => strFromU8(parts["xl/workbook.xml"]!);
  const parts = unpack(name(sales, ["Profit", cell("B4")]));
  parts["xl/workbook.xml"] = strToU8(xml(parts).replace("</definedNames>", `<definedName name="Budget">${SHEET.replaceAll("'", "''")}</definedName><definedName name="fig_Profit" localSheetId="0">Sheet1!$A$1</definedName></definedNames>`));
  const file = setName(pack(parts), "fig_Profit", null);
  expect(xml(unpack(file))).toContain('name="Budget"');
  expect(xml(unpack(file))).toContain('localSheetId="0"');
});

test("shows a number without a format the way Excel does", () => {
  const file = applyEdit(engine, sales, (workbook) => write(workbook.getSheetByName(SHEET), 8, 0, 1234567.891));
  expect(opened(name(file, ["Plain", cell("A9")]), readNamedFigures)[0]!.content).toBe("1234567.891");
});

test("suggests the words beside the cells, and others when those are taken", () => {
  opened(sales, (workbook) => {
    expect(suggestLabel(workbook, parseCells(cell("B4"))!, [])).toBe("Profit");
    expect(suggestLabel(workbook, parseCells(cell("C4"))!, ["fig_profit"])).toBe("Profit Feb");
    expect(suggestLabel(workbook, parseCells(cell("A1:C4"))!, [])).toBe("Q1 north");
  });
});

test("a job keeps its report and adds the figures people named", () => {
  const job = budgetVsActual.commands.reduce((bytes, { edit }) => applyEdit(engine, bytes, edit), applyEdit(engine, blank("xlsx"), budgetVsActual.create));
  const report = publishWorkbook(engine, job, "Book.xlsx").publication;
  const more = publishWorkbook(engine, name(job, ["Company", "Inputs!B3"], ["Scope", "Inputs!B4"]), "Book.xlsx");
  expect(more.publication.figures).toEqual({ ...report.figures, fig_Company: { label: "Company", content: expect.any(String) } });
  expect(more.publication.document.blocks.slice(0, report.document.blocks.length)).toEqual(report.document.blocks);
  expect(more.warnings.map(({ message }) => message).join()).toContain("The figure Scope was left out. The report has a figure with the same name.");
  opened(job, (workbook) => {
    expect(refuseName(workbook, "fig_Sales", parseCells("Variance!D2")!)).toContain("made again");
    expect(refuseName(workbook, "fig_Scope", parseCells("Inputs!B3")!)).toContain("The report has a figure with this name");
    expect(refuseName(workbook, "fig_Company", parseCells("Inputs!B3")!)).toBeNull();
  });
  // Before the comparison is made there is no report, and named cells are enough.
  const start = applyEdit(engine, blank("xlsx"), budgetVsActual.create);
  expect(opened(name(start, ["Company", "Inputs!B3"]), (workbook) => Object.keys(publishOpen(workbook, "Book.xlsx").publication.figures))).toEqual(["fig_Company"]);
});

test("a table that doesn't fit on a slide is announced there and complete in the memo", () => {
  const long = applyEdit(engine, sales, (workbook) => Array.from({ length: 30 }, (_, row) => write(workbook.getSheetByName(SHEET), row + 10, 0, `Row ${row}`)));
  const { publication } = publishWorkbook(engine, name(long, ["List", cell("A11:A40")]), "North.xlsx");
  expect(publication.slides.slides.at(-1)).toMatchObject({ type: "text", points: expect.stringContaining("This table has 30 rows") });
  expect(publication.document.blocks).toContainEqual({ type: "table", figure: "fig_List", widths: [1] });
});
