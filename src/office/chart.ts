import type { Rows } from "./figures.ts";
import { addPart, all, childOf, childrenOf, type Element, escape, insertXml, OFFICE, pack, type Parts, readRelationships, readXml, relate, removeNode, writeXml } from "./package.ts";

const C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const NS = `xmlns:c="${C}" xmlns:a="${A}" xmlns:r="${OFFICE}"`;
const FORMAT = "+#,##0;-#,##0;0";

/**
 * Adds a bar chart that PowerPoint can edit, with its data in a small workbook inside. Rows are a label and an amount.
 * Each bar carries its own label at its end, with room for it on both sides, because labels on the axis would lie over
 * the bars that go the other way.
 */
export function addChart(parts: Parts, rows: Rows): string {
  const text = (size: number) => `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${size}"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>`;
  const none = "<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>";
  const chart = addPart(
    parts,
    "ppt/charts/chart#.xml",
    "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
    `<c:chartSpace ${NS}><c:roundedCorners val="0"/><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="0.18"/><c:y val="0.01"/><c:w val="0.64"/><c:h val="0.98"/></c:manualLayout></c:layout>
<c:barChart><c:barDir val="bar"/><c:grouping val="clustered"/><c:varyColors val="0"/><c:ser><c:idx val="0"/><c:order val="0"/>${seriesXml(rows)}</c:ser><c:gapWidth val="60"/><c:axId val="1"/><c:axId val="2"/></c:barChart>
<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="maxMin"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="none"/><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="CFCFCF"/></a:solidFill></a:ln></c:spPr>${text(1400)}<c:crossAx val="2"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>
<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="1"/><c:axPos val="t"/><c:numFmt formatCode="${FORMAT}" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="1"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>
${none}</c:plotArea><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>${none}${text(1400)}</c:chartSpace>`,
  );
  const data = addPart(parts, "ppt/embeddings/Microsoft_Excel_Sheet#.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", dataWorkbook(rows));
  const root = readXml(parts, chart);
  insertXml(root, `<c:externalData ${NS} r:id="${relate(parts, chart, "package", data)}"><c:autoUpdate val="0"/></c:externalData>`);
  writeXml(parts, chart, root);
  return chart;
}

export function readChart(parts: Parts, chart: string): Rows {
  const series = all(readXml(parts, chart), C, "ser")[0];
  const heading = cached(childOf(series, C, "tx"))[0] ?? "";
  const labels = cached(childOf(series, C, "cat"));
  const amounts = cached(childOf(series, C, "val")).map(Number);
  return [["", heading], ...labels.map((label, index) => [label, amounts[index] ?? 0])];
}

/** Replaces the data of the first series. Whatever else someone changed about the chart stays. */
export function writeChart(parts: Parts, chart: string, rows: Rows): void {
  const root = readXml(parts, chart);
  const series = all(root, C, "ser")[0];
  if (!series) return;
  const own = ["tx", "invertIfNegative", "dPt", "dLbls", "cat", "val"];
  const replaced = [...series.children].filter((child) => own.includes(child.localName ?? ""));
  const labels = childOf(series, C, "dLbls");
  const anchor = [...series.children].findLast((child) => replaced.includes(child))?.nextSibling ?? null;
  const fresh = readFragment(seriesXml(rows));
  for (const element of fresh) {
    const node = element.localName === "dLbls" && labels ? labels : root.ownerDocument!.importNode(element, true);
    series.insertBefore(node, anchor);
  }
  for (const element of replaced) if (element !== labels) removeNode(element);
  writeXml(parts, chart, root);
  const data = readRelationships(parts, chart).find(({ type }) => type.endsWith("/package"))?.target;
  if (data) parts[data] = dataWorkbook(rows);
}

const readFragment = (xml: string) => {
  const holder = `<c:ser ${NS}>${xml}</c:ser>`;
  const parts: Parts = {};
  writeXml(parts, "series", holder);
  return [...readXml(parts, "series").children];
};

function cached(element: Element | undefined): string[] {
  if (!element) return [];
  const values: string[] = [];
  for (const point of all(element, C, "pt")) values[Number(point.getAttribute("idx"))] = childrenOf(point, C, "v")[0]?.textContent ?? "";
  return values;
}

function seriesXml(rows: Rows): string {
  const points = rows.slice(1);
  const last = points.length + 1;
  const cache = (column: number) => points.map((row, index) => `<c:pt idx="${index}"><c:v>${escape(String(row[column]))}</c:v></c:pt>`).join("");
  const fill = (color: string) => `<c:spPr><a:solidFill><a:schemeClr val="${color}"/></a:solidFill></c:spPr>`;
  // The colours of the template: the third accent is for worse, the second for better.
  const colors = points.map((row, index) => `<c:dPt><c:idx val="${index}"/><c:invertIfNegative val="0"/><c:bubble3D val="0"/>${fill(Number(row[1]) < 0 ? "accent3" : "accent2")}</c:dPt>`);
  return `<c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>${escape(String(rows[0]?.[1] ?? ""))}</c:v></c:pt></c:strCache></c:strRef></c:tx>${fill("accent2")}<c:invertIfNegative val="0"/>${colors.join("")}<c:dLbls><c:numFmt formatCode="${FORMAT}" sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:dLblPos val="outEnd"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="1"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/><c:separator>  </c:separator></c:dLbls><c:cat><c:strRef><c:f>Sheet1!$A$2:$A$${last}</c:f><c:strCache><c:ptCount val="${points.length}"/>${cache(0)}</c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>Sheet1!$B$2:$B$${last}</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${points.length}"/>${cache(1)}</c:numCache></c:numRef></c:val>`;
}

/** The smallest workbook Excel opens. PowerPoint shows it when someone chooses to edit the chart's data. */
function dataWorkbook(rows: Rows): Uint8Array {
  const main = "application/vnd.openxmlformats-officedocument.spreadsheetml";
  const parts: Parts = {};
  writeXml(parts, "[Content_Types].xml", `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${main}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${main}.worksheet+xml"/></Types>`);
  relate(parts, "", "officeDocument", "xl/workbook.xml");
  const id = relate(parts, "xl/workbook.xml", "worksheet", "xl/worksheets/sheet1.xml");
  writeXml(parts, "xl/workbook.xml", `<workbook xmlns="${S}" xmlns:r="${OFFICE}"><sheets><sheet name="Sheet1" sheetId="1" r:id="${id}"/></sheets></workbook>`);
  const cell = (value: string | number, name: string) =>
    typeof value === "number" ? `<c r="${name}"><v>${value}</v></c>` : `<c r="${name}" t="inlineStr"><is><t xml:space="preserve">${escape(value)}</t></is></c>`;
  const sheet = rows.map((row, index) => `<row r="${index + 1}">${row.map((value, column) => cell(value, `${"AB"[column]}${index + 1}`)).join("")}</row>`);
  writeXml(parts, "xl/worksheets/sheet1.xml", `<worksheet xmlns="${S}"><sheetData>${sheet.join("")}</sheetData></worksheet>`);
  return pack(parts);
}
