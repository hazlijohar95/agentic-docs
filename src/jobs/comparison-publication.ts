import { distance, money, signed } from "../lib/format.ts";
import type { Block } from "../office/document.ts";
import { type Figures, slug } from "../office/figures.ts";
import type { Slide } from "../office/slides.ts";
import type { BasisWords, Publication, Report } from "./job.ts";

/** As many accounts as fit on a slide in a readable size. */
const SLIDE_BARS = 12;
const SLIDE_ROWS = 9;

/** Writes the memo and the slides for a comparison. */
export function publishComparison(report: Report): Publication {
  const { title, basis, company, period, currency, totals } = report;
  const lines = [...report.lines].sort((a, b) => a.variance - b.variance);
  const marked = lines.filter(({ flagged }) => flagged).sort((a, b) => Math.abs(b.variance) - Math.abs(a.variance));
  const result = totals.at(-1);
  const keys = totals.map(({ label }) => ({ label, actual: `fig_${slug(label)}_actual`, distance: `fig_${slug(label)}_distance` }));
  const largest = lines.length > SLIDE_BARS ? [...lines].sort((a, b) => Math.abs(b.variance) - Math.abs(a.variance)).slice(0, SLIDE_BARS) : lines;

  const figures: Figures = {
    fig_scope: { label: "Company and period", content: `${company}, ${period}` },
    fig_units: { label: "Currency note", content: `Amounts in ${currency}` },
    fig_headline: { label: "Headline", content: result ? `${result.label} is ${distance(result, basis)}` : "No totals yet" },
    fig_totals: {
      label: "Totals",
      content: [["", "Actual", basis.heading, "Variance"], ...totals.map(({ label, actual, base, variance }) => [label, money(actual), money(base), signed(variance)])],
    },
    fig_marked: { label: "Marked variances", content: markedRows(marked, basis) },
    fig_marked_top: { label: "Marked variances", content: markedRows(marked, basis, SLIDE_ROWS) },
    fig_variances: {
      label: "Variance by account",
      content: [["", "Variance"], ...largest.sort((a, b) => a.variance - b.variance).map(({ label, variance }) => [label, Math.round(variance)])],
    },
    fig_variances_note: {
      label: "Chart note",
      content: `Amounts in ${currency}. Red is worse than ${basis.than}, blue is better.${lines.length > largest.length ? ` The ${largest.length} largest of ${lines.length} accounts.` : ""}`,
    },
  };
  totals.forEach((total, index) => {
    figures[keys[index]!.actual] = { label: total.label, content: money(total.actual) };
    figures[keys[index]!.distance] = { label: `${total.label} against ${basis.than}`, content: distance(total, basis) };
  });

  const blocks: Block[] = [
    { type: "title", text: title },
    { type: "subtitle", text: [{ figure: "fig_scope" }, ". ", { figure: "fig_units" }, "."] },
    { type: "heading", text: "Summary" },
    ...keys.map(({ label, actual, distance }): Block => ({ type: "paragraph", text: [`${label}: `, { figure: actual }, ". That is ", { figure: distance }, "."] })),
    { type: "table", figure: "fig_totals", widths: [0.4, 0.2, 0.2, 0.2] },
    { type: "heading", text: "Marked variances" },
    { type: "paragraph", text: "These accounts pass both limits set in the workbook." },
    { type: "table", figure: "fig_marked", widths: [0.2, 0.13, 0.13, 0.13, 0.41] },
  ];
  const slides: Slide[] = [
    { type: "title", title, subtitle: { figure: "fig_scope" } },
    {
      type: "figures",
      title: { figure: "fig_headline" },
      // The slide has room for four. The memo has them all.
      items: keys.filter(({ label }) => !label.startsWith("Other ")).map(({ label, actual, distance }) => ({ label, value: { figure: actual }, note: { figure: distance } })),
    },
    { type: "chart", title: "Variance by account", figure: "fig_variances", note: { figure: "fig_variances_note" } },
    { type: "table", title: "Marked variances", figure: "fig_marked_top", widths: [0.18, 0.11, 0.11, 0.11, 0.49] },
  ];
  return {
    figures,
    document: { fileName: `${title} memo.docx`, blocks },
    slides: { fileName: `${title} slides.pptx`, slides },
  };
}

function markedRows(lines: Report["lines"], basis: BasisWords, limit = lines.length): string[][] {
  const heading = ["Account", "Actual", basis.heading, "Variance", "Comment"];
  if (!lines.length) return [heading, ["No variance passes both limits.", "", "", "", ""]];
  // The last row says how many are left out, so a short table is never mistaken for the whole list.
  const shown = lines.length > limit ? lines.slice(0, limit - 1) : lines;
  const rows = shown.map(({ label, actual, base, variance, comment }) => [label, money(actual), money(base), signed(variance), comment || "No comment yet"]);
  return lines.length > shown.length ? [heading, ...rows, [`${lines.length - shown.length} more in the workbook`, "", "", "", ""]] : [heading, ...rows];
}
