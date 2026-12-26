import { readFileSync } from "node:fs";
import { initWasm } from "@extend-ai/react-xlsx/vanilla";
import { strFromU8, strToU8 } from "fflate";
import { beforeAll, expect, test } from "vitest";
import { budgetVsActual } from "../src/jobs/budget-vs-actual.ts";
import { refuseStructure } from "../src/jobs/publish.ts";
import { fillFormula, followCells, followName, followRule } from "../src/lib/formula.ts";
import { parseCells, readNamedFigures } from "../src/lib/named-figures.ts";
import { cellKey, moveSources, type SourcedCell } from "../src/lib/sheet.ts";
import type { Structure } from "../src/lib/structure.ts";
import { applyEdit, type Engine, findDifferences, readValue, type Workbook, type Worksheet } from "../src/lib/workbook.ts";
import { setName } from "../src/office/names.ts";
import { pack, type Parts, unpack } from "../src/office/package.ts";
import { changeStructure } from "../src/office/structure.ts";

let engine: Engine;
beforeAll(async () => {
  engine = await initWasm(readFileSync(new URL("../src/engine/duke_sheets.wasm", import.meta.url)));
});

const rows = (kind: Structure["kind"], at: number, count = 1, like?: number): Structure => ({ sheet: "Data", axis: "row", kind, at: at - 1, count, ...(like && { like: like - 1 }) });
const cols = (kind: Structure["kind"], letter: string, count = 1, like?: string): Structure => ({ sheet: "Data", axis: "col", kind, at: letter.charCodeAt(0) - 65, count, ...(like && { like: like.charCodeAt(0) - 65 }) });

test("references follow their cells", () => {
  const cases: [Structure, string, string][] = [
    [rows("insert", 3), "A2+A3+$A$4", "A2+A4+$A$5"],
    [rows("insert", 3, 2), "SUM(B2:B5)+SUM(B3:B5)+SUM(B1:B2)", "SUM(B2:B7)+SUM(B5:B7)+SUM(B1:B2)"],
    [rows("delete", 3), "A2+A3+A4", "A2+#REF!+A3"],
    [rows("delete", 2, 2), "SUM(B2:B5)+SUM(B1:B3)+SUM(B2:B3)", "SUM(B2:B3)+SUM(B1:B1)+SUM(#REF!)"],
    [cols("insert", "B"), "A1+B1+AA10+SUM(A:B)+SUM($B:$C)", "A1+C1+AB10+SUM(A:C)+SUM($C:$D)"],
    [cols("delete", "B"), "A1+B1+C1+SUM(A:C)+SUM(B:B)", "A1+#REF!+B1+SUM(A:B)+SUM(#REF!)"],
    // What doesn't move along this axis stays, and so do whole columns that lose or get rows.
    [rows("insert", 1), "SUM(B:B)+SUM(2:3)+SUM(A1:A1048576)", "SUM(B:B)+SUM(3:4)+SUM(A1:A1048576)"],
    [cols("insert", "A"), "SUM(2:3)", "SUM(2:3)"],
    [rows("insert", 1), "B5:B2", "B3:B6"],
    [rows("insert", 3), "data!A5+'Data'!A5+Other!A5+'Data 2'!A5", "data!A6+'Data'!A6+Other!A5+'Data 2'!A5"],
    [rows("delete", 5), "Data!A5+Data!A6", "#REF!+Data!A5"],
  ];
  for (const [change, before, after] of cases) expect(followCells(before, "Data", change)).toBe(after);
});

test("only real references in a formula change", () => {
  const same = ['"A5"&"say ""A5"""', "LOG10(5)+ATAN2(1,2)", "TAX_A5+A5_x+Rate.A5", "Sales[A5]+Sales[[#Totals],[A5]:[B6]]", "[1]Data!A5+'[Book A5.xlsx]Data'!A5", "Data:Other!A5", "#REF!A5+#REF!", "1E5+2.5E+5", "ABCD5+XFE5+A0"];
  for (const formula of same) expect(followCells(formula, "Data", rows("insert", 1))).toBe(formula);
  expect(followCells('IF(A5="A5",Data!$B$5,A5#)', "Data", rows("insert", 1))).toBe('IF(A6="A5",Data!$B$6,A6#)');
  // On another sheet a reference without a sheet name means that sheet.
  expect(followCells("A5+Data!A5", "Other", rows("insert", 1))).toBe("A5+Data!A6");
});

test("a filled formula, a name and a rule each have their own idea of a reference", () => {
  expect(fillFormula("A1*$B$1+C$1+$D1", 2, 1)).toBe("B3*$B$1+D$1+$D3");
  expect(followName("Data!$A$5:$B$9,Data!$A5,Data!$1:$2", rows("insert", 2))).toBe("Data!$A$6:$B$10,Data!$A5,Data!$1:$3");
  // A rule for A2:A10 that compares each cell with the one above it, when row 2 goes.
  const start = { before: 1, left: 2, after: 1, isOne: false };
  expect(followRule("A2<>A1+$B$5", "Data", rows("delete", 2), start)).toBe("A2<>A1+$B$4");
  expect(followRule("Other!A2", "Data", rows("delete", 2), start)).toBe("Other!A3");
});

/** A workbook written by hand, so that it has what Excel writes and the engine doesn't. */
const NS = `xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`;
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
function workbook({ data, after = "", before = "", other = "", names = "", sheetRels = "", parts = {} }: { data: string; before?: string; after?: string; other?: string; names?: string; sheetRels?: string; parts?: Record<string, string> }): Uint8Array {
  const blank = unpack(new Uint8Array(readFileSync(new URL("../public/blank.xlsx", import.meta.url))));
  const files: Record<string, string> = {
    "[Content_Types].xml": `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/><Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>`,
    "_rels/.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    "xl/workbook.xml": `<workbook ${NS}><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Other" sheetId="2" r:id="rId2"/></sheets>${names && `<definedNames>${names}</definedNames>`}<calcPr calcId="191029"/></workbook>`,
    "xl/_rels/workbook.xml.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${REL}/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="${REL}/styles" Target="styles.xml"/><Relationship Id="rId4" Type="${REL}/calcChain" Target="calcChain.xml"/></Relationships>`,
    "xl/calcChain.xml": `<calcChain ${NS}><c r="A1" i="1"/></calcChain>`,
    "xl/worksheets/sheet1.xml": `<worksheet ${NS}>${before}<sheetData>${data}</sheetData>${after}</worksheet>`,
    "xl/worksheets/sheet2.xml": `<worksheet ${NS}><sheetData>${other}</sheetData></worksheet>`,
    ...(sheetRels && { "xl/worksheets/_rels/sheet1.xml.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheetRels}</Relationships>` }),
    ...parts,
  };
  return pack({ "xl/styles.xml": blank["xl/styles.xml"]!, ...Object.fromEntries(Object.entries(files).map(([name, text]) => [name, strToU8(text)])) });
}

const text = (parts: Parts, name: string) => strFromU8(parts[name]!);
const sheetXml = (bytes: Uint8Array, sheet = 1) => text(unpack(bytes), `xl/worksheets/sheet${sheet}.xml`);
function opened<T>(bytes: Uint8Array, use: (sheet: Worksheet, workbook: Workbook) => T, sheet = "Data"): T {
  const workbook = engine.Workbook.fromBytes(bytes);
  try {
    expect(findDifferences(workbook), "every result in the file is the calculated one").toEqual([]);
    return use(workbook.getSheetByName(sheet), workbook);
  } finally {
    workbook.free();
  }
}
const column = (sheet: Worksheet, col: number, length: number) => Array.from({ length }, (_, row) => readValue(sheet, row, col));

test("cells, shared formulas, other sheets and results move together", () => {
  const file = workbook({
    data: `<row r="1" spans="1:3"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B4" si="0">A1*2</f><v>2</v></c></row><row r="2"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0"/><v>4</v></c></row><row r="3" ht="30" customHeight="1"><c r="A3" s="0"><v>3</v></c><c r="B3"><f t="shared" si="0"/><v>6</v></c></row><row r="4"><c><v>4</v></c><c><f t="shared" si="0"/><v>8</v></c></row><row r="6"><c r="A6"><f>SUM(A1:A4)</f><v>10</v></c></row>`,
    other: `<row r="1"><c r="A1"><f t="shared" ref="A1:A4" si="0">Data!A1</f><v>1</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>2</v></c></row><row r="3"><c r="A3"><f t="shared" si="0"/><v>3</v></c></row><row r="4"><c r="A4"><f t="shared" si="0"/><v>4</v></c></row>`,
  });
  const inserted = changeStructure(engine, file, rows("insert", 3, 2, 3));
  opened(inserted, (sheet) => {
    expect(column(sheet, 0, 8)).toEqual([1, 2, null, null, 3, 4, null, 10]);
    expect(column(sheet, 1, 6)).toEqual([2, 4, null, null, 6, 8]);
    expect([sheet.getFormulaAt(4, 1), sheet.getFormulaAt(7, 0)]).toEqual(["=A5*2", "=SUM(A1:A6)"]);
    expect([sheet.getRowHeight(2), sheet.getRowHeight(3), sheet.getRowHeight(4)]).toEqual([30, 30, 30]);
  });
  opened(inserted, (sheet) => expect(Array.from({ length: 4 }, (_, row) => sheet.getFormulaAt(row, 0))).toEqual(["=Data!A1", "=Data!A2", "=Data!A5", "=Data!A6"]), "Other");

  const deleted = changeStructure(engine, file, rows("delete", 1));
  opened(deleted, (sheet) => {
    expect(column(sheet, 0, 5)).toEqual([2, 3, 4, null, 9]);
    expect(column(sheet, 1, 3)).toEqual([4, 6, 8]);
  });
  opened(deleted, (sheet) => expect(column(sheet, 0, 4)).toEqual(["#REF!", 2, 3, 4]), "Other");
  // The file itself has the new total, not only what the engine makes of it.
  expect(sheetXml(deleted)).toMatch(/<f>SUM\(A1:A3\)<\/f><v>9<\/v>/);
  const parts = unpack(deleted);
  expect(parts["xl/calcChain.xml"]).toBeUndefined();
  expect(text(parts, "[Content_Types].xml") + text(parts, "xl/_rels/workbook.xml.rels")).not.toContain("calcChain");
  expect(text(parts, "xl/workbook.xml")).toContain('fullCalcOnLoad="1"');
});

test("results the engine can't work out stay as Excel saved them", () => {
  const file = workbook({
    data: `<row r="1"><c r="A1"><f>[1]Data!A1</f><v>77</v></c><c r="B1"><f>A1*2</f><v>154</v></c><c r="C1"><f>_xlfn.NOTKNOWN(1)</f><v>5</v></c><c r="D1"><f>A3+A4</f><v>3</v></c></row><row r="2"><c r="A2"><f>A1+A3</f><v>78</v></c></row><row r="3"><c r="A3"><v>1</v></c></row><row r="4"><c r="A4"><v>2</v></c></row>`,
  });
  const results = (bytes: Uint8Array) => [...sheetXml(bytes).matchAll(/<c r="(\w+)"[^>]*><f>[^<]*<\/f><v>([^<]*)<\/v>/g)].map(([, cell, value]) => `${cell} ${value}`);
  expect(results(changeStructure(engine, file, rows("insert", 2)))).toEqual(["A1 77", "B1 154", "C1 5", "D1 3", "A3 78"]);
  // What the change itself breaks is an error, also in a formula with something the engine doesn't know.
  expect(results(changeStructure(engine, file, rows("delete", 3)))).toEqual(["A1 77", "B1 154", "C1 5", "D1 #REF!", "A2 #REF!"]);
});

test("adding rows and taking them out again gives the same workbook", () => {
  const file = workbook({
    data: `<row r="1"><c r="A1"><v>5</v></c><c r="B1"><f>A1+A4</f><v>12</v></c></row><row r="4"><c r="A4"><v>7</v></c><c r="C4"><f>SUM($A$1:A4)</f><v>12</v></c></row>`,
    before: `<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews><cols><col min="1" max="2" width="20" customWidth="1"/></cols>`,
    after: `<mergeCells count="1"><mergeCell ref="D1:E4"/></mergeCells>`,
    names: `<definedName name="fig_Total">Data!$C$4</definedName>`,
  });
  for (const change of [rows("insert", 1), rows("insert", 3, 4), cols("insert", "A", 2, "A"), cols("insert", "C")]) {
    const back = changeStructure(engine, changeStructure(engine, file, change), { ...change, kind: "delete" });
    const [before, after] = [file, back].map((bytes) => sheetXml(bytes));
    expect(after).toBe(sheetXml(changeStructure(engine, file, rows("insert", 1000))));
    expect(after!.match(/<sheetData>.*<\/sheetData>/)![0]).toBe(before!.match(/<sheetData>.*<\/sheetData>/)![0]);
    expect(text(unpack(back), "xl/workbook.xml")).toContain("Data!$C$4<");
  }
});

test("everything on a sheet that names cells follows them", () => {
  const file = workbook({
    before: `<dimension ref="A1:F9"/><sheetViews><sheetView workbookViewId="0"><pane xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"/><selection pane="bottomRight" activeCell="B5" sqref="B5"/></sheetView></sheetViews><cols><col min="2" max="3" width="20" customWidth="1"/></cols>`,
    data: `<row r="1"><c r="A1"><v>1</v></c></row>`,
    after: `<autoFilter ref="A2:C9"><filterColumn colId="2"><filters><filter val="x"/></filters></filterColumn></autoFilter><mergeCells count="2"><mergeCell ref="A4:B5"/><mergeCell ref="E8:F8"/></mergeCells><conditionalFormatting sqref="A3:A9 C3:C4"><cfRule type="expression" priority="1"><formula>$B3&gt;$F$8</formula></cfRule></conditionalFormatting><conditionalFormatting sqref="D4"><cfRule type="expression" priority="2"><formula>D4&gt;1</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="list" sqref="B3:B9"><formula1>$F$3:$F$9</formula1></dataValidation></dataValidations><hyperlinks><hyperlink ref="A9" location="Data!B9"/></hyperlinks><rowBreaks count="1" manualBreakCount="1"><brk id="5" max="16383" man="1"/></rowBreaks><extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:sparklineGroup><x14:colorSeries rgb="FF000000"/><x14:sparklines><x14:sparkline><xm:f>Data!A4:C4</xm:f><xm:sqref>D4</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>`,
    names: `<definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1:$F$9</definedName><definedName name="Line">Data!$A$4</definedName>`,
  });
  const inserted = unpack(changeStructure(engine, file, rows("insert", 2)));
  const xml = text(inserted, "xl/worksheets/sheet1.xml");
  for (const part of ['ySplit="3" topLeftCell="B4"', 'activeCell="B6"', 'autoFilter ref="A3:C10"', 'ref="A5:B6"', 'sqref="A4:A10 C4:C5"', "$B4&gt;$F$9", "D5&gt;1", 'sqref="B4:B10"', "$F$4:$F$10", 'ref="A10" location="Data!B10"', 'id="6"', "<xm:f>Data!A5:C5</xm:f><xm:sqref>D5</xm:sqref>"]) expect(xml).toContain(part);
  expect(text(inserted, "xl/workbook.xml")).toMatch(/Data!\$A\$1:\$F\$10<.*Data!\$A\$5</);

  // Row 4 has the only cell of a rule and of a small chart, and one of the two rows of a merged block.
  const deleted = unpack(changeStructure(engine, file, rows("delete", 4)));
  const less = text(deleted, "xl/worksheets/sheet1.xml");
  expect(less).not.toMatch(/sparkline|extLst|sqref="D4"/);
  for (const part of ['ref="A4:B4"', 'sqref="A3:A8 C3"', "$B3&gt;$F$7"]) expect(less).toContain(part);
  expect(text(deleted, "xl/workbook.xml")).toContain('name="Line">#REF!<');

  const wider = text(unpack(changeStructure(engine, file, cols("insert", "C", 1, "B"))), "xl/worksheets/sheet1.xml");
  for (const part of ['min="2" max="4"', 'ref="A2:D9"', 'colId="3"', 'sqref="A3:A9 D3:D4"', "$B3&gt;$G$8"]) expect(wider).toContain(part);
  const narrower = text(unpack(changeStructure(engine, file, cols("delete", "B"))), "xl/worksheets/sheet1.xml");
  for (const part of ['min="2" max="2"', 'ref="A2:B9"', 'colId="1"', 'mergeCell ref="A4:A5"']) expect(narrower).toContain(part);
  expect(narrower).not.toContain("dataValidation");
  const single = text(unpack(changeStructure(engine, file, cols("delete", "E"))), "xl/worksheets/sheet1.xml");
  expect(single).toContain('<mergeCells count="1"><mergeCell ref="A4:B5"/></mergeCells>');
});

const table = (columns: string[], ref: string, attributes = "") =>
  `<table ${NS} id="1" name="Sales" displayName="Sales" ref="${ref}" ${attributes}><autoFilter ref="${ref}"/><tableColumns count="${columns.length}">${columns.map((name, index) => `<tableColumn id="${index + 1}" name="${name}"/>`).join("")}</tableColumns></table>`;
const inline = (address: string, value: string) => `<c r="${address}" t="inlineStr"><is><t>${value}</t></is></c>`;
const withTable = () =>
  workbook({
    data: `<row r="2">${inline("A2", "Item")}${inline("B2", "Net sales")}${inline("C2", "Tax")}</row><row r="3">${inline("A3", "x")}<c r="B3"><v>10</v></c><c r="C3"><v>1</v></c></row><row r="4">${inline("A4", "y")}<c r="B4"><v>20</v></c><c r="C4"><v>2</v></c></row><row r="6"><c r="A6"><f>SUM(Sales[Net sales])</f><v>30</v></c></row>`,
    after: `<tableParts count="1"><tablePart r:id="rId1"/></tableParts>`,
    sheetRels: `<Relationship Id="rId1" Type="${REL}/table" Target="../tables/table1.xml"/>`,
    parts: { "xl/tables/table1.xml": table(["Item", "Net sales", "Tax"], "A2:C4") },
  });

test("a table grows and shrinks, and stays a table Excel accepts", () => {
  const taller = changeStructure(engine, withTable(), rows("insert", 4, 1, 4));
  expect(text(unpack(taller), "xl/tables/table1.xml")).toContain('ref="A2:C5"');
  const wider = unpack(changeStructure(engine, withTable(), cols("insert", "B", 2, "B")));
  expect(text(wider, "xl/tables/table1.xml")).toMatch(/ref="A2:E4".*<tableColumns count="5"><tableColumn id="1" name="Item"\/><tableColumn [^>]*id="4" name="Column1"\/><tableColumn [^>]*id="5" name="Column2"\/><tableColumn id="2" name="Net sales"\/>/);
  // Excel calls a file damaged when a heading differs from the name of its column.
  opened(pack(wider), (sheet) => expect(Array.from({ length: 5 }, (_, col) => readValue(sheet, 1, col))).toEqual(["Item", "Column1", "Column2", "Net sales", "Tax"]));

  const narrower = changeStructure(engine, withTable(), cols("delete", "C"));
  expect(text(unpack(narrower), "xl/tables/table1.xml")).toMatch(/ref="A2:B4".*<tableColumns count="2">/);
  const gone = unpack(changeStructure(engine, withTable(), rows("delete", 2, 3)));
  expect(Object.keys(gone).filter((name) => name.includes("table"))).toEqual([]);
  expect(text(gone, "xl/worksheets/sheet1.xml") + text(gone, "[Content_Types].xml") + text(gone, "xl/worksheets/_rels/sheet1.xml.rels")).not.toMatch(/tablePart|table1/);
});

test("refuses what would tear something apart, and says what", () => {
  const refused = (bytes: Uint8Array, change: Structure) => {
    try {
      changeStructure(engine, bytes, change);
    } catch (error) {
      return error instanceof Error ? error.message : "";
    }
    return "";
  };
  expect(refused(withTable(), rows("delete", 2))).toContain("Row 2 has the headings of the table Sales");
  expect(refused(withTable(), rows("delete", 3, 2))).toContain("at least one row");
  expect(refused(withTable(), cols("delete", "B"))).toContain("A formula uses the column Net sales");
  const array = workbook({ data: `<row r="1"><c r="A1"><f t="array" ref="A1:A3">ROW(A1:A3)</f><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3"><v>3</v></c></row>` });
  expect(refused(array, rows("insert", 2))).toContain("Data!A1:A3 holds one formula for all its cells");
  expect(refused(array, rows("insert", 1))).toBe("");
  const locked = workbook({ data: "", after: `<sheetProtection sheet="1" insertRows="0"/>` });
  expect([refused(locked, rows("insert", 1)), refused(locked, rows("delete", 1))]).toEqual(["", expect.stringContaining("is protected")]);
  const full = workbook({ data: `<row r="1048576"><c r="A1048576"><v>1</v></c></row>` });
  expect(refused(full, rows("insert", 1))).toContain("pushed off the sheet");
  expect(refused(full, { ...rows("insert", 1), sheet: "Nope" })).toContain("no sheet called Nope");
});

test("a formula that spills spills again", () => {
  const blank = new Uint8Array(readFileSync(new URL("../public/blank.xlsx", import.meta.url)));
  const file = applyEdit(engine, blank, (workbook) => {
    workbook.addSheet("Data");
    const sheet = workbook.getSheetByName("Data");
    [3, 1, 2].forEach((value, row) => sheet.setCell(`A${row + 1}`, value));
    sheet.setFormula("C1", "=SORT(A1:A3)");
    sheet.setFormula("D1", "=SUM(C1#)");
  });
  const shorter = changeStructure(engine, file, rows("delete", 2));
  opened(shorter, (sheet) => expect([column(sheet, 2, 4), readValue(sheet, 0, 3)]).toEqual([[2, 3, null, null], 5]));
  expect(sheetXml(shorter, 2)).toContain('ref="C1:C2"');
  opened(changeStructure(engine, file, rows("insert", 2)), (sheet) => {
    expect(sheet.getFormulaAt(0, 2)).toBe("=SORT(A1:A4)");
    expect(column(sheet, 2, 3)).toEqual([1, 2, 3]);
  });
});

test("comments, pictures and charts move with their cells", () => {
  const anchor = (from: number, to: number, attributes = "") => `<xdr:twoCellAnchor ${attributes}><xdr:from><xdr:col>1</xdr:col><xdr:colOff>5</xdr:colOff><xdr:row>${from}</xdr:row><xdr:rowOff>9</xdr:rowOff></xdr:from><xdr:to><xdr:col>4</xdr:col><xdr:colOff>5</xdr:colOff><xdr:row>${to}</xdr:row><xdr:rowOff>9</xdr:rowOff></xdr:to><xdr:clientData/></xdr:twoCellAnchor>`;
  const shape = (row: number) => `<v:shape id="s${row}"><br><x:ClientData ObjectType="Note"><x:Anchor>2, 15, ${row}, 2, 4, 31, ${row + 4}, 1</x:Anchor><x:Row>${row}</x:Row><x:Column>0</x:Column></x:ClientData></v:shape>`;
  const file = workbook({
    data: `<row r="1"><c r="A1"><v>1</v></c></row>`,
    sheetRels: ["comments", "vmlDrawing", "drawing"].map((type, index) => `<Relationship Id="rId${index + 1}" Type="${REL}/${type}" Target="../${["comments1.xml", "drawings/v.vml", "drawings/d.xml"][index]}"/>`).join(""),
    parts: {
      "xl/comments1.xml": `<comments ${NS}><authors><author/></authors><commentList><comment ref="A3" authorId="0"><text><t>a</t></text></comment><comment ref="A6" authorId="0"><text><t>b</t></text></comment></commentList></comments>`,
      "xl/drawings/v.vml": `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shapetype id="t"/>${shape(2)}${shape(5)}</xml>`,
      "xl/drawings/d.xml": `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">${anchor(1, 5)}${anchor(1, 5, 'editAs="oneCell"')}${anchor(2, 2)}</xdr:wsDr>`,
      "xl/drawings/_rels/d.xml.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/chart" Target="../charts/chart1.xml"/></Relationships>`,
      "xl/charts/chart1.xml": `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:f>Data!$A$1:$A$5</c:f><c:f>Other!$A$1:$A$5</c:f></c:chartSpace>`,
    },
  });
  const moved = unpack(changeStructure(engine, file, rows("insert", 3)));
  expect(text(moved, "xl/comments1.xml").match(/ref="\w+"/g)).toEqual(['ref="A4"', 'ref="A7"']);
  expect(text(moved, "xl/drawings/v.vml")).toMatch(/2, 15, 3, 2, 4, 31, 7, 1<\/x:Anchor><x:Row>3<.*<x:Row>6</);
  expect(text(moved, "xl/drawings/d.xml").match(/<xdr:row>\d+/g)!.map((row) => Number(row.slice(9)))).toEqual([1, 6, 1, 5, 3, 3]);
  expect(text(moved, "xl/charts/chart1.xml")).toMatch(/Data!\$A\$1:\$A\$6<.*Other!\$A\$1:\$A\$5</);
  const less = unpack(changeStructure(engine, file, rows("delete", 3)));
  expect(text(less, "xl/comments1.xml").match(/ref="\w+"/g)).toEqual(['ref="A5"']);
  expect(text(less, "xl/drawings/v.vml").match(/<v:shape /g)).toHaveLength(1);
});

test("a named figure follows its cells", () => {
  const file = setName(workbook({ data: `<row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><f>A1*3</f><v>3</v></c></row>` }), "fig_Triple", parseCells("Data!A2")!);
  const figure = (bytes: Uint8Array) => opened(bytes, (_, workbook) => readNamedFigures(workbook)[0]);
  expect(figure(changeStructure(engine, file, rows("insert", 1)))).toMatchObject({ content: "3", cells: { start: { row: 2, col: 0 } } });
  expect(figure(changeStructure(engine, file, rows("delete", 2)))).toMatchObject({ content: null, problem: expect.stringContaining("#REF!") });
});

test("a job still finds its report, and says where nothing can be added", () => {
  const blank = new Uint8Array(readFileSync(new URL("../public/blank.xlsx", import.meta.url)));
  const compare = budgetVsActual.commands.find(({ id }) => id === "compare")!;
  const file = applyEdit(engine, applyEdit(engine, blank, budgetVsActual.create), compare.edit);
  const report = (bytes: Uint8Array) => opened(bytes, (_, workbook) => ({ problem: budgetVsActual.problem(workbook), report: budgetVsActual.report(workbook)! }), "Variance");
  const before = report(file);
  for (const sheet of ["Actuals", "Budget", "Variance"]) {
    const change: Structure = { sheet, axis: "row", kind: "insert", at: 3, count: 2, like: 3 };
    expect(refuseStructure(budgetVsActual, change)).toBeNull();
    const after = report(changeStructure(engine, file, change));
    expect(after.problem).toBeNull();
    expect(after.report.totals).toEqual(before.report.totals);
    expect(after.report.lines.map(({ label, variance }) => [label, variance])).toEqual(before.report.lines.map(({ label, variance }) => [label, variance]));
  }
  expect(refuseStructure(budgetVsActual, { ...cols("insert", "B"), sheet: "Actuals" })).toContain("first 3 columns of Actuals by place, so nothing can be added or deleted there. After column C");
  expect(refuseStructure(budgetVsActual, { ...rows("delete", 1), sheet: "Budget" })).toContain("first row of Budget");
  expect(refuseStructure(null, rows("delete", 1))).toBeNull();
});

test("the sources of cells follow them, and leave with them", () => {
  const sourced = (stored: number): SourcedCell => ({ documentId: "d", column: "c", source: { value: "", quote: "", page: 1, boxes: [], status: "check", reason: null }, stored, confirmed: false });
  const cells = new Map([["Data", 1], ["Data", 4], ["Other", 4]].map(([sheet, row]) => [cellKey(String(sheet), { row: Number(row), col: 0 }), sourced(Number(row))]));
  expect([...moveSources(cells, rows("insert", 3)).keys()]).toEqual([cellKey("Data", { row: 1, col: 0 }), cellKey("Data", { row: 5, col: 0 }), cellKey("Other", { row: 4, col: 0 })]);
  expect([...moveSources(cells, rows("delete", 5)).keys()]).toEqual([cellKey("Data", { row: 1, col: 0 }), cellKey("Other", { row: 4, col: 0 })]);
});
