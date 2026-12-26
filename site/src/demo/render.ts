import { publishComparison } from "../../../src/jobs/comparison-publication.ts";
import type { Publication, Report } from "../../../src/jobs/job.ts";
import { money, signed } from "../../../src/lib/format.ts";
import type { Block } from "../../../src/office/document.ts";
import { type Figures, type Rows, rowsOf, type Text, textOf } from "../../../src/office/figures.ts";
import type { Slide } from "../../../src/office/slides.ts";
import { type Account, type Limits, LIMITS, PERIODS, reportOf } from "./model.ts";

/** Draws the workbook, the memo and the slides as HTML. The words come from the code that writes the real files. */
export const publish = (accounts: readonly Account[]): Publication => publishComparison(reportOf(accounts));

export const escape = (text: string) => text.replace(/[&<>"]/g, (character) => `&#${character.charCodeAt(0)};`);
const columnName = (index: number) => String.fromCharCode(65 + index);
const accounting = (value: number) => (Math.round(value) ? (value < 0 ? `(${money(-value)})` : money(value)) : "-");

/** Text with its linked figures, each under its key. */
function words(text: Text | Text[], figures: Figures): string {
  return (Array.isArray(text) ? text : [text])
    .map((part) => (typeof part === "string" ? escape(part) : `<span class="fig" data-key="${part.figure}">${escape(textOf(figures, part))}</span>`))
    .join("");
}

const isAmount = (cell: string | number | undefined) => /^[+-]?[\d,]+$/.test(String(cell));

export function tableRows(rows: Rows): string {
  const [head = [], ...body] = rows;
  const align = (index: number) => (isAmount(body[0]?.[index]) ? ' class="number"' : "");
  const line = (tag: string) => (row: Rows[number]) => `<tr>${row.map((cell, index) => `<${tag}${align(index)}>${escape(String(cell))}</${tag}>`).join("")}</tr>`;
  return `<thead>${line("th")(head)}</thead><tbody>${body.map(line("td")).join("")}</tbody>`;
}

function table(figures: Figures, key: string, widths: number[]): string {
  const columns = widths.map((width) => `<col style="width:${width * 100}%">`).join("");
  return `<table class="fig" data-key="${key}"><colgroup>${columns}</colgroup>${tableRows(rowsOf(figures, key))}</table>`;
}

function block(item: Block, figures: Figures): string {
  if (item.type === "table") return table(figures, item.figure, item.widths);
  const text = words(item.text, figures);
  return item.type === "title" ? `<p class="memo-title">${text}</p>` : item.type === "heading" ? `<p class="memo-heading">${text}</p>` : `<p class="memo-${item.type}">${text}</p>`;
}

export const memo = ({ document, figures }: Publication) => document.blocks.map((item) => block(item, figures)).join("");

/** The rows of the variance chart, worst first. */
export function bars(rows: Rows): string {
  const lines = rows.slice(1).map(([label, value]) => ({ label: String(label), value: Number(value) }));
  const widest = Math.max(1, ...lines.map(({ value }) => Math.abs(value)));
  return lines
    .map(({ label, value }) => `<div class="bar ${value < 0 ? "is-worse" : "is-better"}"><span>${escape(label)}</span><i style="--w:${Math.abs(value) / widest}"></i><b>${signed(value)}</b></div>`)
    .join("");
}

function slide(item: Slide, figures: Figures): string {
  const title = `<p class="slide-title">${words(item.title, figures)}</p>`;
  switch (item.type) {
    case "title":
      return `<div class="slide slide-cover">${title}<p>${words(item.subtitle, figures)}</p></div>`;
    case "text":
      return `<div class="slide">${title}<p>${words(item.points, figures)}</p></div>`;
    case "figures":
      return `<div class="slide">${title}<div class="slide-figures">${item.items
        .map(({ label, value, note }) => `<div>${label === undefined ? "" : `<p>${escape(label)}</p>`}<p class="slide-value">${words(value, figures)}</p>${note === undefined ? "" : `<p>${words(note, figures)}</p>`}</div>`)
        .join("")}</div></div>`;
    case "chart":
      return `<div class="slide">${title}<div class="slide-chart fig" data-key="${item.figure}">${bars(rowsOf(figures, item.figure))}</div><p class="slide-note">${words(item.note, figures)}</p></div>`;
    case "table":
      return `<div class="slide">${title}${table(figures, item.figure, item.widths)}</div>`;
  }
}

export const slides = ({ slides, figures }: Publication) => slides.slides.map((item) => slide(item, figures));

const row = (index: number, cells: string) => `<tr><th scope="row">${index}</th>${cells}</tr>`;
/** Empty rows below the last one, for a window that is taller than the sheet. */
const blank = (from: number, columns: number) => `<tbody class="blank" aria-hidden="true">${Array.from({ length: 40 - from }, (_, index) => row(from + index, "<td></td>".repeat(columns))).join("")}</tbody>`;
const letters = (count: number) => `<thead><tr><th></th>${Array.from({ length: count }, (_, index) => `<th scope="col">${columnName(index)}</th>`).join("")}</tr></thead>`;

/** The Actuals sheet. Its amounts can be changed. */
export function actuals(accounts: readonly Account[]): string {
  const head = ["Code", "Account", "Type", ...PERIODS].map((name, index) => `<td class="head${index > 2 ? " number" : ""}">${name}</td>`).join("");
  const body = accounts.map(({ code, label, type, amounts }, index) => {
    const cells = amounts.map((amount, period) => {
      const [address, first] = [`${columnName(period + 3)}${index + 2}`, index === 1 && period === 2];
      return `<td class="number"><input data-account="${index}" data-period="${period}" data-address="${address}" value="${amount ? money(amount) : "-"}" inputmode="decimal" autocomplete="off" spellcheck="false"${first ? "" : ' tabindex="-1"'} aria-label="${escape(label)}, ${PERIODS[period]}, cell ${address}"></td>`;
    });
    return row(index + 2, `<td>${code}</td><td>${escape(label)}</td><td>${type}</td>${cells.join("")}`);
  });
  return `<table class="sheet sheet-actuals">${letters(6)}<tbody>${row(1, head)}${body.join("")}</tbody>${blank(accounts.length + 2, 6)}</table>`;
}

/** The Variance sheet, with the formula of each amount as the app writes it. */
export function variance(accounts: readonly Account[], limits: Limits = LIMITS): string {
  const report: Report = reportOf(accounts, limits);
  const last = accounts.length + 1;
  const total = accounts.length + 3;
  const sum = (sheet: string, at: number) => `=SUMPRODUCT(('${sheet}'!$A$2:$A$${last}=$A${at})*'${sheet}'!$D$2:$F$${last})`;
  const cell = (value: number, formula: string, address: string, extra = "") => `<td class="number${extra}" data-formula="${escape(formula)}" data-address="${address}" tabindex="${address === `F${total + 2}` ? 0 : -1}">${accounting(value)}</td>`;
  const lines = report.lines.map(({ label, actual, base, variance, flagged }, index) => {
    const at = index + 2;
    const { code, type } = accounts[index]!;
    return row(
      at,
      `<td>${code}</td><td>${escape(label)}</td>${cell(actual, sum("Actuals", at), `D${at}`)}${cell(base, sum("Budget", at), `E${at}`)}${cell(variance, type === "Revenue" ? `=D${at}-E${at}` : `=E${at}-D${at}`, `F${at}`)}<td class="${flagged ? (variance < 0 ? "is-worse" : "is-better") : ""}">${flagged ? (variance < 0 ? "Worse" : "Better") : ""}</td>`,
    );
  });
  const totals = report.totals.map(({ label, actual, base, variance }, index) => {
    const at = total + index;
    const of = (column: string) => (index === 2 ? `=${column}${total}${column === "F" ? "+" : "-"}${column}${total + 1}` : `=SUMIFS(${column}$2:${column}$${last},$C$2:$C$${last},"${index ? "Cost" : "Revenue"}")`);
    return row(at, `<td></td><td><b>${label}</b></td>${cell(actual, of("D"), `D${at}`, " total")}${cell(base, of("E"), `E${at}`, " total")}${cell(variance, of("F"), `F${at}`, " total")}<td></td>`);
  });
  const names = ["A", "B", "D", "E", "F", "H"].map((name) => `<th scope="col">${name}</th>`).join("");
  const head = ["Code", "Account", "Actual", "Budget", "Variance", "Status"].map((name, index) => `<td class="head${index > 1 && index < 5 ? " number" : ""}">${name}</td>`).join("");
  return `<table class="sheet sheet-variance" role="grid" aria-label="Variance"><thead><tr><th></th>${names}</tr></thead><tbody>${row(1, head)}${lines.join("")}${row(last + 1, "<td></td>".repeat(6))}${totals.join("")}</tbody>${blank(total + totals.length, 6)}</table>`;
}
