import { fillFormula, followCells, followName, followRule, mapReferences, type RuleStart } from "../lib/formula.ts";
import { cuts, LIMIT, movePlace, moveSpan, reverse, type Structure } from "../lib/structure.ts";
import { address, type Engine, type Workbook, type Worksheet } from "../lib/workbook.ts";
import { type Element, escape, insertXml, pack, type Parts, readRelationships, readXml, removeNode, removeRelationship, unpack, writeXml } from "./package.ts";
import { cellAt, dropAttributes, type FileCell, type FileValue, joinSheet, readAttribute, readFileValue, readFormula, type SheetData, splitSheet, writeFileValue, writeFormula } from "./sheet-data.ts";

/** Why rows or columns can't be added or taken out here. Written for the person who tried. */
export class StructureError extends Error {}

const refuse = (message: string) => new StructureError(message);

/**
 * Adds or takes out rows or columns, and lets everything that points at cells follow them: formulas, names, tables,
 * formats, rules, comments, pictures and charts. It works on the file, so a workbook keeps what the engine doesn't
 * know. The engine only calculates the new results.
 */
export function changeStructure(engine: Engine, bytes: Uint8Array, change: Structure): Uint8Array {
  const parts = unpack(bytes);
  const book = readRelationships(parts, "").find(({ type }) => type.endsWith("/officeDocument"))?.target;
  if (!book) throw new Error("This isn't an Excel workbook.");
  const root = readXml(parts, book);
  const targets = new Map(readRelationships(parts, book).map(({ id, target }) => [id, target]));
  const sheets = descendants(root, "sheet").flatMap((sheet) => {
    const part = targets.get(sheet.attributes ? ([...sheet.attributes].find(({ localName, prefix }) => localName === "id" && prefix)?.value ?? "") : "");
    return part && parts[part] ? [{ name: sheet.getAttribute("name") ?? "", part }] : [];
  });
  const own = sheets.find(({ name }) => name === change.sheet);
  if (!own) throw refuse(`There is no sheet called ${change.sheet}.`);

  const context: Context = { parts, change, columnsUsed: new Set(), columnsGone: [] };
  followPivots(context, own.part, readRelationships(parts, book));
  const headings = followTables(context, own);
  for (const { name, part } of sheets) followSheet(context, name, part, part === own.part ? headings : null);
  for (const { table, column } of context.columnsGone) {
    // A formula that names a column which is gone makes Excel call the file damaged.
    if ([...context.columnsUsed].flatMap(columnsIn).includes(column.toLowerCase())) throw refuse(`A formula uses the column ${column} of the table ${table}. Change the formula first.`);
  }
  for (const { part } of sheets) followDrawings(context, part, part === own.part);
  followBook(context, book, root);
  return calculate(engine, parts, sheets, bytes, change);
}

interface Context {
  parts: Parts;
  change: Structure;
  /** What formulas have in brackets, such as `[Amount]` or `[[#Totals],[Amount]]`. */
  columnsUsed: Set<string>;
  columnsGone: { table: string; column: string }[];
}

/** `[@[Net sales]]` and `[[Net sales]:[Tax]]` name columns inside another pair of brackets, and `[@Tax]` doesn't. */
const columnsIn = (brackets: string): string[] =>
  (brackets.slice(1, -1).match(/\[(?:[^[\]']|'.)*\]/g)?.map((name) => name.slice(1, -1)) ?? [brackets.slice(1, -1)]).map((name) => name.replace(/^@/, "").replace(/'(.)/g, "$1").trim().toLowerCase());

interface Heading {
  row: number;
  col: number;
  text: string;
}

const descendants = (root: Element, ...names: string[]): Element[] => [...root.getElementsByTagName("*")].filter(({ localName }) => names.includes(localName ?? ""));
const childNamed = (element: Element, name: string): Element | undefined => [...element.children].find(({ localName }) => localName === name);

/** Blocks as `sqref` lists them, without those that are gone. */
function followAreas(areas: string, change: Structure): string {
  return areas.trim().split(/\s+/).map((area) => followCells(area, change.sheet, change)).filter((area) => area !== "#REF!").map((area) => area.replace(/^([^:]+):\1$/, "$1")).join(" ");
}

/** The rows or columns that a list of blocks covers along the axis of the change. */
function spansOf(areas: string, { axis }: Structure): [first: number, last: number][] {
  const spans: [number, number][] = [];
  mapReferences(areas, (reference) => {
    const { first, last } = reference[axis] ?? { first: 0, last: LIMIT[axis] - 1 };
    spans.push([first, last]);
    return reference;
  });
  return spans;
}

// ---- Cells and rules ----

function followSheet(context: Context, name: string, part: string, headings: Heading[] | null): void {
  const { parts, change } = context;
  const xml = new TextDecoder().decode(parts[part]);
  const isOwn = headings !== null;
  if (!/<(?:[\w.-]+:)?sheetData[\s/>]/.test(xml)) return;
  if (!isOwn && !/<(?:[\w.-]+:)?(?:f|formula|formula1|formula2|cfvo|hyperlink)[\s>]/.test(xml)) return;
  const { data, rest } = splitSheet(xml);
  let changed = followFormulas(context, name, data, isOwn);
  if (isOwn) {
    movePlaces(data, change);
    for (const { row, col, text } of headings) {
      const cell = cellAt(data, row, col);
      cell.attributes = `${dropAttributes(cell.attributes, "t")} t="inlineStr"`;
      cell.body = `<${data.prefix}is><${data.prefix}t>${escape(text)}</${data.prefix}t></${data.prefix}is>`;
    }
  }
  const holder: Parts = { sheet: new TextEncoder().encode(rest) };
  const root = readXml(holder, "sheet");
  if (isOwn) {
    if (descendants(root, "sheetProtection").some((protection) => isLocked(protection, change))) throw refuse(`The sheet ${name} is protected. Remove its protection in Excel first.`);
    followOwnRest(root, change);
    changed = true;
  } else if (followRules(root, name, change)) changed = true;
  // The sheet lists its tables, and the parts of those that are gone aren't there any more.
  const tables = new Set(readRelationships(parts, part).map(({ id }) => id));
  for (const table of descendants(root, "tablePart")) {
    const id = [...table.attributes].find(({ localName }) => localName === "id")?.value;
    if (id && !tables.has(id)) drop(table);
  }
  recount(root);
  if (!changed) return;
  writeXml(holder, "sheet", root);
  writeXml(parts, part, joinSheet(data, new TextDecoder().decode(holder.sheet)));
}

function isLocked(protection: Element, { axis, kind }: Structure): boolean {
  const isOn = (name: string, normally: boolean) => {
    const value = protection.getAttribute(name);
    return value === null ? normally : value === "1" || value === "true";
  };
  return isOn("sheet", false) && isOn(`${kind}${axis === "row" ? "Rows" : "Columns"}`, true);
}

/** Changes the formulas in the cells, before those move. Returns whether any is different. */
function followFormulas(context: Context, sheet: string, data: SheetData, isOwn: boolean): boolean {
  const { change, columnsUsed } = context;
  interface Shared {
    row: number;
    col: number;
    text: string;
  }
  const shared = new Map<string, Shared>();
  const formulas: { cell: FileCell; attributes: string; old: string; text: string; group: string | null }[] = [];
  const torn: { row: [number, number]; col: [number, number]; anchor: FileCell }[] = [];
  for (const { row, cells } of data.rows) {
    for (const cell of cells) {
      const formula = readFormula(cell);
      if (!formula) continue;
      let { attributes, text } = formula;
      const type = readAttribute(attributes, "t");
      const area = readAttribute(attributes, "ref");
      let group: string | null = null;
      if (type === "shared") {
        // Cells below the first one have no text of their own. Theirs is that of the first one, filled down to them.
        group = readAttribute(attributes, "si") ?? "";
        const first = shared.get(group);
        if (text) shared.set(group, first ?? { row, col: cell.col, text });
        else if (first) text = fillFormula(first.text, row - first.row, cell.col - first.col);
      } else if (isOwn && area && (type === "array" || type === "dataTable")) {
        const [span] = spansOf(area, change);
        if (span && cuts(change, ...span)) {
          // Excel lets a formula that spills be torn and spills it again, but not one that was entered for a block.
          if (type === "dataTable" || !readAttribute(cell.attributes, "cm")) throw refuse(`${sheet}!${area} holds one formula for all its cells, and only a part of it would change. Remove that formula first.`);
          torn.push({ row: spansOf(area, { ...change, axis: "row" })[0]!, col: spansOf(area, { ...change, axis: "col" })[0]!, anchor: cell });
          attributes = `${dropAttributes(attributes, "ref")} ref="${address(row, cell.col)}"`;
        }
        const moved = followCells(readAttribute(attributes, "ref") ?? area, sheet, change);
        attributes = `${dropAttributes(attributes, "ref")} ref="${moved}"`;
      }
      if (type === "dataTable" && isOwn) {
        for (const name of ["r1", "r2"] as const) {
          const input = readAttribute(attributes, name);
          if (!input) continue;
          const moved = followCells(input, sheet, change);
          if (moved === "#REF!") throw refuse(`${sheet}!${input} is an input of a data table. Remove the data table first.`);
          attributes = `${dropAttributes(attributes, name)} ${name}="${moved}"`;
        }
      }
      const isGone = isOwn && movePlace(change, change.axis === "row" ? row : cell.col) === null;
      formulas.push({ cell, attributes, old: text, text: followCells(text, sheet, change, (brackets) => !isGone && columnsUsed.add(brackets)), group });
    }
  }
  // A shared formula can only stay one while all its cells are still filled from the first.
  const split = new Set(formulas.filter(({ old, text, group }) => group !== null && (isOwn || old !== text)).map(({ group }) => group));
  let changed = false;
  for (const { cell, attributes, old, text, group } of formulas) {
    if (group !== null ? !split.has(group) : !isOwn && old === text) continue;
    writeFormula(cell, data.prefix, group === null ? attributes : dropAttributes(attributes, "t", "ref", "si"), text);
    changed = true;
  }
  for (const { row, col, anchor } of torn) clearSpill(data, row, col, anchor);
  return changed;
}

function clearSpill(data: SheetData, [top, bottom]: [number, number], [left, right]: [number, number], anchor: FileCell): void {
  for (const { row, cells } of data.rows) {
    if (row < top || row > bottom) continue;
    for (const cell of cells) if (cell !== anchor && cell.col >= left && cell.col <= right) writeFileValue(cell, data.prefix, null);
  }
}

const hasContent = ({ body }: FileCell) => body !== "";

/** Moves the cells themselves, and gives new ones the format of the row or column they were added for. */
function movePlaces(data: SheetData, change: Structure): void {
  const { axis, kind, at, count, like } = change;
  const lost = (cells: FileCell[]) => {
    if (kind === "insert" && cells.some(hasContent)) throw refuse(`There is content at the end of ${change.sheet} that would be pushed off the sheet.`);
  };
  if (axis === "col") {
    for (const line of data.rows) {
      const style = kind === "insert" && like !== undefined ? readAttribute(line.cells.find(({ col }) => col === like)?.attributes ?? "", "s") : null;
      const kept: FileCell[] = [];
      for (const cell of line.cells) {
        const col = movePlace(change, cell.col);
        if (col === null) lost([cell]);
        else kept.push({ ...cell, col });
      }
      if (style) kept.push(...Array.from({ length: count }, (_, index) => ({ col: at + index, attributes: `s="${style}"`, body: "" })));
      line.cells = kept.sort((a, b) => a.col - b.col);
    }
    return;
  }
  const model = kind === "insert" ? data.rows.find(({ row }) => row === like) : undefined;
  const rows = data.rows.flatMap((line) => {
    const row = movePlace(change, line.row);
    if (row === null) lost(line.cells);
    return row === null ? [] : [{ ...line, row }];
  });
  if (model) {
    const attributes = dropAttributes(model.attributes, "hidden", "collapsed");
    const cells = model.cells.flatMap(({ col, attributes }) => {
      const style = readAttribute(attributes, "s");
      return style ? [{ col, attributes: `s="${style}"`, body: "" }] : [];
    });
    if (attributes.trim() || cells.length) for (let row = at; row < at + count; row += 1) rows.push({ row, attributes, cells: cells.map((cell) => ({ ...cell })) });
  }
  data.rows = rows.sort((a, b) => a.row - b.row);
}

/** Removes an element, and what held only it, because Excel calls a file with an empty list damaged. */
function drop(element: Element): void {
  const parent = element.parentNode;
  removeNode(element);
  if (!parent || !("localName" in parent) || !("children" in parent)) return;
  const holder = parent as Element;
  if (!holder.children.length && holder.parentNode && holder !== holder.ownerDocument?.documentElement) {
    drop(holder.localName === "sparklines" ? (holder.parentNode as Element) : holder);
  }
}

function recount(root: Element): void {
  for (const list of descendants(root, "mergeCells", "dataValidations", "rowBreaks", "colBreaks", "tableParts")) {
    if (list.hasAttribute("count")) list.setAttribute("count", String(list.children.length));
    if (list.hasAttribute("manualBreakCount")) list.setAttribute("manualBreakCount", String([...list.children].filter((item) => item.getAttribute("man") === "1").length));
  }
}

const RULES = ["conditionalFormatting", "dataValidation"];
const RULE_FORMULAS = ["formula", "formula1", "formula2", "f"];

/** The formulas of rules and small charts, and where links in the workbook go. Returns whether any is different. */
function followRules(root: Element, sheet: string, change: Structure): boolean {
  let changed = false;
  const update = (old: string, next: string, write: (text: string) => void) => {
    if (old === next) return;
    write(next);
    changed = true;
  };
  for (const rule of descendants(root, ...RULES)) {
    const areas = areasOf(rule);
    const start = areas && sheet === change.sheet ? startOf(areas, change) : { before: 0, left: 0, after: 0, isOne: false };
    if (!start) continue;
    for (const formula of descendants(rule, ...RULE_FORMULAS)) {
      if (!formula.children.length) update(formula.textContent ?? "", followRule(formula.textContent ?? "", sheet, change, start), (text) => void (formula.textContent = text));
    }
    for (const limit of descendants(rule, "cfvo")) {
      const value = limit.getAttribute("val");
      if (value) update(value, followRule(value, sheet, change, start), (text) => limit.setAttribute("val", text));
    }
  }
  for (const group of descendants(root, "sparklineGroup")) {
    for (const formula of descendants(group, "f")) update(formula.textContent ?? "", followCells(formula.textContent ?? "", sheet, change), (text) => void (formula.textContent = text));
  }
  for (const link of descendants(root, "hyperlink")) {
    const location = link.getAttribute("location");
    const next = location && followCells(location, sheet, change);
    if (location && next && next !== "#REF!") update(location, next, (text) => link.setAttribute("location", text));
  }
  return changed;
}

const areasOf = (rule: Element): string | null => rule.getAttribute("sqref") ?? childNamed(rule, "sqref")?.textContent ?? null;

/** Where the first cell of a rule goes, or null when none of its cells is left. */
function startOf(areas: string, change: Structure): RuleStart | null {
  const spans = spansOf(areas, change);
  const left = spans.filter(([first, last]) => moveSpan(change, first, last)).map(([first, last]) => (movePlace(change, first) === null && last >= change.at + change.count ? change.at + change.count : first));
  if (!left.length) return null;
  const first = Math.min(...left);
  const before = Math.min(...spans.map(([first]) => first));
  return { before, left: first, isOne: spans.every(([first, last]) => first === before && last === before), after: Math.min(...spans.flatMap(([first, last]) => moveSpan(change, first, last)?.[0] ?? [])) };
}

/** Everything on the changed sheet besides its cells. */
function followOwnRest(root: Element, change: Structure): void {
  const { axis, kind, at, count, like } = change;
  // The rules come first, because they need to know where they were.
  followRules(root, change.sheet, change);
  for (const element of [...root.getElementsByTagName("*")]) {
    const name = element.localName;
    if (name === "sheetView" || name === "pane") followView(element, change);
    else if (name === "col" && axis === "col") {
      const [first, last] = [Number(element.getAttribute("min")) - 1, Number(element.getAttribute("max")) - 1];
      const span = moveSpan(change, first, last);
      if (!span) {
        drop(element);
        continue;
      }
      // New columns get the width and format of the one they were added for.
      const isLike = kind === "insert" && like !== undefined && like >= first && like <= last;
      element.setAttribute("min", String((isLike ? Math.min(span[0], at) : span[0]) + 1));
      element.setAttribute("max", String((isLike ? Math.max(span[1], at + count - 1) : span[1]) + 1));
    } else if (name === "brk" && element.parentNode?.nodeName.endsWith(axis === "row" ? "rowBreaks" : "colBreaks")) {
      const place = movePlace(change, Number(element.getAttribute("id")));
      if (place === null || place === 0) drop(element);
      else element.setAttribute("id", String(place));
    } else if (name === "selection") {
      const cell = followAreas(element.getAttribute("activeCell") ?? "A1", change);
      const areas = followAreas(element.getAttribute("sqref") ?? "A1", change);
      const isKept = cell && areas;
      element.setAttribute("activeCell", isKept ? cell : "A1");
      element.setAttribute("sqref", isKept ? areas : "A1");
    } else if (name === "autoFilter") followFilter(element, change);
    else if (name === "from" || name === "to") {
      if (name === "from") followAnchor(element.parentNode as Element, change);
    } else if (name === "inputCells" || name === "cellWatch") {
      const cell = followAreas(element.getAttribute("r") ?? "", change);
      if (cell) element.setAttribute("r", cell);
      else drop(element);
    } else {
      const attribute = element.hasAttribute("sqref") ? "sqref" : element.hasAttribute("ref") ? "ref" : null;
      const holder = name === "sqref" ? element : null;
      if (!attribute && !holder) continue;
      const old = (attribute ? element.getAttribute(attribute) : element.textContent) ?? "";
      const areas = followAreas(old, change);
      const isAlone = name === "mergeCell" && !areas.includes(":");
      if (name === "dimension") element.setAttribute("ref", areas || "A1");
      else if (!areas || isAlone) drop(holder ? (holder.parentNode as Element) : element);
      else if (attribute) element.setAttribute(attribute, areas);
      else element.textContent = areas;
    }
  }
}

/** Frozen rows and columns grow and shrink with what happens in them, and the view stays where it was. */
function followView(element: Element, change: Structure): void {
  const { axis, kind, at, count } = change;
  const split = axis === "row" ? "ySplit" : "xSplit";
  const top = element.getAttribute("topLeftCell");
  let frozen = 0;
  if (element.localName === "pane" && (element.getAttribute("state") ?? "").startsWith("frozen")) {
    const start = spansOf((element.parentNode as Element).getAttribute("topLeftCell") ?? "A1", change)[0]?.[0] ?? 0;
    const size = Number(element.getAttribute(split) ?? 0);
    if (size) {
      const span = moveSpan(change, start, start + size - 1);
      const next = kind === "insert" && at <= start ? size + (at === start ? count : 0) : span ? span[1] - span[0] + 1 : 1;
      element.setAttribute(split, String(next));
      frozen = start + next;
    }
  }
  if (!top) return;
  // New rows at the top of the view are shown instead of scrolled past.
  const next = mapReferences(top, (reference) => {
    const old = reference[axis];
    if (!old) return reference;
    const place = Math.max(kind === "insert" && old.first === at ? at : (movePlace(change, old.first) ?? at), frozen);
    return { ...reference, [axis]: { ...old, first: place, last: place } };
  });
  element.setAttribute("topLeftCell", next);
}

/** A filter ends when its headings go. Those of its columns that are left keep their choice. */
function followFilter(filter: Element, change: Structure): void {
  const area = filter.getAttribute("ref") ?? "";
  const [span] = spansOf(area, change);
  const moved = span && moveSpan(change, ...span);
  if (!span || !moved || (change.axis === "row" && movePlace(change, span[0]) === null)) return drop(filter);
  filter.setAttribute("ref", followAreas(area, change));
  if (change.axis === "row") return;
  for (const column of [...filter.children].filter(({ localName }) => localName === "filterColumn")) {
    const place = movePlace(change, span[0] + Number(column.getAttribute("colId")));
    if (place === null) removeNode(column);
    else column.setAttribute("colId", String(place - moved[0]));
  }
}

// ---- Tables and pivot tables ----

const partsOf = (parts: Parts, part: string, type: string) => readRelationships(parts, part).filter((relationship) => relationship.type.endsWith(`/${type}`));

/** Moves the tables of the changed sheet, and returns the headings that new columns in them need. */
function followTables(context: Context, { name: sheet, part }: { name: string; part: string }): Heading[] {
  const { parts, change } = context;
  const headings: Heading[] = [];
  for (const { id, target } of partsOf(parts, part, "table")) {
    const table = readXml(parts, target);
    const title = table.getAttribute("displayName") ?? table.getAttribute("name") ?? "";
    const area = table.getAttribute("ref") ?? "";
    const [[top, bottom], [left, right]] = [spansOf(area, { ...change, axis: "row" })[0]!, spansOf(area, { ...change, axis: "col" })[0]!];
    const [first, last] = change.axis === "row" ? [top, bottom] : [left, right];
    const moved = followAreas(area, change);
    if (!moved) {
      removeRelationship(parts, part, id);
      removePart(parts, target);
      continue;
    }
    table.setAttribute("ref", moved);
    const headerRows = Number(table.getAttribute("headerRowCount") ?? 1);
    const totalRows = Number(table.getAttribute("totalsRowCount") ?? 0);
    if (change.kind === "delete" && change.axis === "row" && cuts(change, first, last)) {
      if (headerRows && movePlace(change, top) === null) throw refuse(`Row ${top + 1} has the headings of the table ${title}. Delete the whole table instead.`);
      const isTotalGone = totalRows > 0 && movePlace(change, bottom) === null;
      if (isTotalGone) {
        table.removeAttribute("totalsRowCount");
        table.setAttribute("totalsRowShown", "0");
      }
      const [start = 0, end = 0] = spansOf(moved, change)[0] ?? [];
      if (end - start + 1 - headerRows - (isTotalGone ? 0 : totalRows) < 1) throw refuse(`The table ${title} needs at least one row under its headings. Delete the whole table instead.`);
    }
    const columns = descendants(table, "tableColumns")[0];
    if (change.axis === "col" && columns && cuts(change, first, last)) {
      if (table.getAttribute("tableType") === "queryTable") throw refuse(`The table ${title} is filled from a data connection, so its columns can only change in Excel.`);
      const items = [...columns.children];
      if (change.kind === "delete") {
        items.forEach((column, index) => {
          if (movePlace(change, left + index) !== null) return;
          context.columnsGone.push({ table: title, column: unescapeName(column.getAttribute("name") ?? "") });
          removeNode(column);
        });
      } else {
        const taken = new Set(items.map((column) => (column.getAttribute("name") ?? "").toLowerCase()));
        let id = Math.max(...items.map((column) => Number(column.getAttribute("id"))));
        let number = 1;
        for (let index = 0; index < change.count; index += 1) {
          while (taken.has(`column${number}`)) number += 1;
          const text = `Column${number}`;
          taken.add(text.toLowerCase());
          id += 1;
          insertXml(columns, `<tableColumn xmlns="${table.namespaceURI}" id="${id}" name="${text}"/>`, items[change.at - left] ?? null);
          if (headerRows) headings.push({ row: top, col: change.at + index, text });
        }
      }
      columns.setAttribute("count", String(columns.children.length));
    }
    for (const element of descendants(table, "autoFilter")) followFilter(element, change);
    for (const element of descendants(table, "sortState", "sortCondition")) {
      const areas = followAreas(element.getAttribute("ref") ?? "", change);
      if (areas) element.setAttribute("ref", areas);
      else drop(element);
    }
    writeXml(parts, target, table);
  }
  // Tables on every sheet can have formulas that point here.
  for (const name of Object.keys(parts).filter((name) => /\/tables\/[^/]+\.xml$/i.test(name))) {
    const table = readXml(parts, name);
    const isOwn = partsOf(parts, part, "table").some(({ target }) => target === name);
    let changed = false;
    for (const formula of descendants(table, "calculatedColumnFormula", "totalsRowFormula")) {
      const old = formula.textContent ?? "";
      const next = followCells(old, isOwn ? sheet : null, change, (brackets) => context.columnsUsed.add(brackets));
      if (next === old) continue;
      formula.textContent = next;
      changed = true;
    }
    if (changed) writeXml(parts, name, table);
  }
  return headings;
}

/** A column name in a table's own XML writes a line break as `_x000a_`. */
const unescapeName = (name: string) => name.replace(/_x([\da-f]{4})_/gi, (_, code: string) => String.fromCharCode(Number.parseInt(code, 16)));

function removePart(parts: Parts, name: string): void {
  delete parts[name];
  const types = readXml(parts, "[Content_Types].xml");
  for (const type of descendants(types, "Override")) if (type.getAttribute("PartName") === `/${name}`) removeNode(type);
  writeXml(parts, "[Content_Types].xml", types);
}

/** A pivot table moves as a whole. Excel doesn't let one be torn either. */
function followPivots({ parts, change }: Context, sheet: string, ofBook: ReturnType<typeof readRelationships>): void {
  for (const { target } of partsOf(parts, sheet, "pivotTable")) {
    const pivot = readXml(parts, target);
    const location = descendants(pivot, "location")[0];
    const area = location?.getAttribute("ref");
    if (!location || !area) continue;
    const [[first, last] = [0, 0]] = spansOf(area, change);
    // Its filters are above it, with an empty row between.
    const filters = change.axis === "row" ? Number(location.getAttribute("rowPageCount") ?? 0) : 0;
    const start = Math.max(0, first - (filters ? filters + 1 : 0));
    if (cuts(change, start, last) || moveSpan(change, start, last) === null) throw refuse(`${change.sheet}!${area} is a pivot table, which can only change in Excel.`);
    location.setAttribute("ref", followAreas(area, change));
    writeXml(parts, target, pivot);
  }
  for (const { target } of ofBook.filter(({ type }) => type.endsWith("/pivotCacheDefinition"))) {
    const cache = readXml(parts, target);
    const source = descendants(cache, "worksheetSource")[0];
    const area = source?.getAttribute("ref");
    if (!source || !area || source.getAttribute("sheet")?.toLowerCase() !== change.sheet.toLowerCase()) continue;
    const moved = followAreas(area, change);
    if (!moved) throw refuse(`${change.sheet}!${area} is the source of a pivot table. Remove the pivot table in Excel first.`);
    source.setAttribute("ref", moved);
    writeXml(parts, target, cache);
  }
}

// ---- Drawings and comments ----

function followDrawings({ parts, change }: Context, sheet: string, isOwn: boolean): void {
  for (const { target: drawing } of partsOf(parts, sheet, "drawing")) {
    if (!parts[drawing]) continue;
    for (const { target, type } of readRelationships(parts, drawing)) {
      if (!/\/chart(Ex)?$/.test(type) || !parts[target]) continue;
      const chart = readXml(parts, target);
      let changed = false;
      for (const formula of descendants(chart, "f")) {
        const old = formula.textContent ?? "";
        const next = followCells(old, null, change);
        if (next === old) continue;
        formula.textContent = next;
        changed = true;
      }
      if (changed) writeXml(parts, target, chart);
    }
    if (!isOwn) continue;
    const root = readXml(parts, drawing);
    for (const from of descendants(root, "from")) followAnchor(from.parentNode as Element, change);
    writeXml(parts, drawing, root);
  }
  for (const { target } of partsOf(parts, sheet, "ctrlProp")) {
    const control = readXml(parts, target);
    const name = isOwn ? change.sheet : null;
    for (const attribute of ["fmlaLink", "fmlaRange", "fmlaTxbx", "fmlaGroup"]) {
      const formula = control.getAttribute(attribute);
      if (formula) control.setAttribute(attribute, followCells(formula, name, change));
    }
    writeXml(parts, target, control);
  }
  if (!isOwn) return;
  for (const type of ["comments", "threadedComment"]) {
    for (const { target } of partsOf(parts, sheet, type)) {
      const comments = readXml(parts, target);
      for (const comment of descendants(comments, type === "comments" ? "comment" : "threadedComment")) {
        const cell = followAreas(comment.getAttribute("ref") ?? "", change);
        if (cell) comment.setAttribute("ref", cell);
        else removeNode(comment);
      }
      writeXml(parts, target, comments);
    }
  }
  for (const { target } of partsOf(parts, sheet, "vmlDrawing")) {
    const vml = parts[target];
    if (vml) parts[target] = new TextEncoder().encode(followShapes(new TextDecoder().decode(vml), change));
  }
}

/** The corners of a picture or chart. One that would lose all its rows or columns keeps its size, so that nothing disappears unseen. */
function moveCorners(change: Structure, from: number, to: number, toOffset: number, isSizeKept: boolean): [from: number, to: number] {
  const start = movePlace(change, from) ?? change.at;
  // A corner exactly on a line belongs to what is before it.
  const end = toOffset === 0 && to > from ? (movePlace(change, to - 1) ?? change.at - 1) + 1 : (movePlace(change, to) ?? change.at);
  return [start, isSizeKept || end < start || (end === start && to > from) ? start + to - from : end];
}

function followAnchor(anchor: Element, change: Structure): void {
  const number = (corner: Element | undefined, name: string) => corner && childNamed(corner, name);
  const { axis } = change;
  const [from, to] = [childNamed(anchor, "from"), childNamed(anchor, "to")];
  const [start, end] = [number(from, axis), number(to, axis)];
  const editAs = anchor.getAttribute("editAs");
  if (!start || editAs === "absolute") return;
  const old = Number(start.textContent);
  if (!end) {
    start.textContent = String(movePlace(change, old) ?? change.at);
    return;
  }
  const isGone = movePlace(change, old) === null;
  const [first, last] = moveCorners(change, old, Number(end.textContent), Number(number(to, `${axis}Off`)?.textContent ?? 0), editAs === "oneCell");
  start.textContent = String(first);
  end.textContent = String(last);
  const offset = number(from, `${axis}Off`);
  if (isGone && offset && editAs !== "oneCell") offset.textContent = "0";
}

/** The boxes of comments and form controls. The format is older than XML and isn't always valid, so it is changed as text. */
function followShapes(vml: string, change: Structure): string {
  return vml.replace(/<v:shape\b[^>]*>[^]*?<\/v:shape>/g, (shape) => {
    const row = /<x:Row>\s*(\d+)\s*<\/x:Row>/.exec(shape)?.[1];
    const col = /<x:Column>\s*(\d+)\s*<\/x:Column>/.exec(shape)?.[1];
    const old = change.axis === "row" ? row : col;
    const place = old === undefined ? null : movePlace(change, Number(old));
    if (old !== undefined && place === null) return "";
    const name = change.axis === "row" ? "Row" : "Column";
    return shape
      .replace(new RegExp(`(<x:${name}>)[^<]*`), (_, tag: string) => `${tag}${place}`)
      .replace(/(<x:Anchor>)([^<]*)/, (all, tag: string, text: string) => {
        const corners = text.split(",").map(Number);
        const at = change.axis === "row" ? 2 : 0;
        const [from, to, offset] = [corners[at], corners[at + 4], corners[at + 5]];
        if (corners.length !== 8 || from === undefined || to === undefined) return all;
        // The box of a comment keeps its size and its distance to the cell.
        const next = place !== null ? [from + place - Number(old), to + place - Number(old)] : moveCorners(change, from, to, offset ?? 0, false);
        [corners[at], corners[at + 4]] = [Math.max(0, next[0]!), Math.max(0, next[1]!)];
        return `${tag}${corners.join(", ")}`;
      })
      .replace(/(<x:Fmla(?:Link|Range|Group|Txbx)>)([^<]*)/g, (_, tag: string, formula: string) => `${tag}${followCells(formula, change.sheet, change)}`);
  });
}

// ---- The workbook ----

function followBook({ parts, change }: Context, book: string, root: Element): void {
  for (const name of descendants(root, "definedName")) {
    const old = name.textContent ?? "";
    const next = followName(old, change);
    if (next === old) continue;
    // Print areas and the like can't refer to cells that are gone.
    if (next.includes("#REF!") && (name.getAttribute("name") ?? "").startsWith("_xlnm.")) drop(name);
    else name.textContent = next;
  }
  const calculation = descendants(root, "calcPr")[0];
  const order = ["sheets", "functionGroups", "externalReferences", "definedNames"];
  const settings = calculation ?? insertXml(root, `<calcPr xmlns="${root.namespaceURI}"/>`, [...root.children][[...root.children].findLastIndex(({ localName }) => order.includes(localName ?? "")) + 1] ?? null);
  settings.setAttribute("fullCalcOnLoad", "1");
  writeXml(parts, book, root);
  // The order of calculation names every cell with a formula. Excel makes it again when it is missing.
  for (const { id, target } of partsOf(parts, book, "calcChain")) {
    removeRelationship(parts, book, id);
    removePart(parts, target);
  }
}

// ---- Results ----

/** What the engine makes of a cell without the change, by its place after it. Undefined for a cell that is new. */
type ResultBefore = (sheet: string, row: number, col: number) => FileValue | undefined;

/**
 * Calculates the changed file and writes the results that the change made different, so that no program shows an old
 * total. The others stay as they were saved, because the engine can't work out everything Excel can: a link to another
 * workbook or a function it doesn't know would become an error.
 */
function calculate(engine: Engine, parts: Parts, sheets: { name: string; part: string }[], original: Uint8Array, change: Structure): Uint8Array {
  const file = pack(parts);
  const workbook = engine.Workbook.fromBytes(file);
  let old: Workbook | undefined;
  const before: ResultBefore = (name, row, col) => {
    const place = (axis: Structure["axis"], at: number) => (name === change.sheet && axis === change.axis ? movePlace(reverse(change), at) : at);
    const [oldRow, oldCol] = [place("row", row), place("col", col)];
    if (oldRow === null || oldCol === null) return undefined;
    // Most changes leave every result as it is, and then this isn't needed.
    if (!old) {
      old = engine.Workbook.fromBytes(original);
      old.calculate();
    }
    return readResult(old.getSheetByName(name), oldRow, oldCol);
  };
  try {
    workbook.calculate();
    const written = sheets.map(({ name, part }) => writeResults(parts, part, workbook, name, before));
    return written.includes(true) ? pack(parts) : file;
  } finally {
    workbook.free();
    old?.free();
  }
}

const isSame = (a: FileValue, b: FileValue) => a?.type === b?.type && (a?.text === b?.text || (a?.type === "n" && Number(a.text) === Number(b?.text)));

function writeResults(parts: Parts, part: string, workbook: Workbook, name: string, before: ResultBefore): boolean {
  const xml = new TextDecoder().decode(parts[part]);
  if (!/<(?:[\w.-]+:)?f[\s/>]/.test(xml) || !workbook.sheetNames.includes(name)) return false;
  const sheet = workbook.getSheetByName(name);
  const { data, rest } = splitSheet(xml);
  let changed = false;
  const update = (cell: FileCell, row: number) => {
    const [old, next] = [readFileValue(cell), readResult(sheet, row, cell.col)];
    if (isSame(old, next)) return;
    // A formula that lost a cell is wrong now, whatever the engine made of it before.
    if (old && !readFormula(cell)?.text.includes("#REF!")) {
      const was = before(name, row, cell.col);
      if (was !== undefined && isSame(was, next)) return;
    }
    writeFileValue(cell, data.prefix, next);
    changed = true;
  };
  const blocks: { row: number; cell: FileCell; attributes: string; area: string; text: string }[] = [];
  for (const { row, cells } of data.rows) {
    for (const cell of cells) {
      const formula = readFormula(cell);
      if (!formula) continue;
      update(cell, row);
      const area = readAttribute(formula.attributes, "ref");
      const type = readAttribute(formula.attributes, "t");
      if (area && (type === "array" || type === "dataTable")) blocks.push({ row, cell, attributes: formula.attributes, area, text: formula.text });
    }
  }
  for (const { row, cell, attributes, area, text } of blocks) {
    const [[top, bottom], [left, right]] = [spansOf(area, ROWS)[0]!, spansOf(area, COLUMNS)[0]!];
    let [lastRow, lastCol] = [bottom, right];
    if (readAttribute(cell.attributes, "cm")) {
      // A formula that spills fills as many cells as its result has now.
      [lastRow, lastCol] = [row, cell.col];
      while (sheet.isSpillTarget(lastRow + 1, cell.col) && isFrom(sheet, lastRow + 1, cell.col, row, cell.col)) lastRow += 1;
      while (sheet.isSpillTarget(row, lastCol + 1) && isFrom(sheet, row, lastCol + 1, row, cell.col)) lastCol += 1;
      if (lastRow !== bottom || lastCol !== right) {
        clearSpill(data, [top, bottom], [left, right], cell);
        const target = lastRow === row && lastCol === cell.col ? address(row, cell.col) : `${address(row, cell.col)}:${address(lastRow, lastCol)}`;
        writeFormula(cell, data.prefix, `${dropAttributes(attributes, "ref")} ref="${target}"`, text);
        changed = true;
      }
    }
    for (let at = row; at <= lastRow; at += 1) for (let col = cell.col; col <= lastCol; col += 1) if (at !== row || col !== cell.col) update(cellAt(data, at, col), at);
  }
  if (changed) writeXml(parts, part, joinSheet(data, rest));
  return changed;
}

const ROWS: Structure = { sheet: "", axis: "row", kind: "insert", at: 0, count: 0 };
const COLUMNS: Structure = { ...ROWS, axis: "col" };

function isFrom(sheet: Worksheet, row: number, col: number, anchorRow: number, anchorCol: number): boolean {
  const source: unknown = sheet.getSpillSource(row, col);
  return typeof source === "object" && source !== null && "row" in source && "col" in source && source.row === anchorRow && source.col === anchorCol;
}

function readResult(sheet: Worksheet, row: number, col: number): FileValue {
  const cell = sheet.getCalculatedValueAt(row, col);
  try {
    if (cell.is_empty) return null;
    if (cell.is_error) return { type: "e", text: cell.asError() ?? cell.toString() };
    if (cell.is_boolean) return { type: "b", text: cell.asBoolean() ? "1" : "0" };
    const number = cell.asNumber();
    return number === undefined ? { type: "str", text: cell.asText() ?? cell.toString() } : { type: "n", text: String(number) };
  } finally {
    cell.free();
  }
}
