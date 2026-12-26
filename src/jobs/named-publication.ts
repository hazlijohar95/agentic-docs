import { type NamedFigure, usableFigures } from "../lib/named-figures.ts";
import type { Block } from "../office/document.ts";
import { isValue, SLIDE_ROWS, widthsOf } from "../office/figures.ts";
import type { Slide } from "../office/slides.ts";
import type { Publication } from "./job.ts";

const VALUES_ON_SLIDE = 4;

/** The memo and slides for a workbook without a report: every figure that was named in it, in the order of the sheets. `about` stands under the title. */
export function publishNamed(fileName: string, named: NamedFigure[], about = ""): Publication {
  const title = fileName.replace(/\.\w+$/, "").trim() || "Figures";
  const subtitle = about || `Figures from ${fileName || "the workbook"}`;
  return {
    figures: usableFigures(named),
    document: { fileName: `${title} memo.docx`, blocks: [{ type: "title", text: title }, { type: "subtitle", text: subtitle }, ...blocksOf(named)] },
    slides: { fileName: `${title} slides.pptx`, slides: [{ type: "title", title, subtitle }, ...slidesOf(named, title)] },
  };
}

/** Puts the figures someone named after those of the report. */
export function addNamed({ figures, document, slides }: Publication, named: NamedFigure[]): Publication {
  if (!named.length) return { figures, document, slides };
  const heading = "More figures";
  return {
    figures: { ...figures, ...usableFigures(named) },
    document: { ...document, blocks: [...document.blocks, { type: "heading", text: heading }, ...blocksOf(named)] },
    slides: { ...slides, slides: [...slides.slides, ...slidesOf(named, heading)] },
  };
}

const blocksOf = (named: NamedFigure[]): Block[] =>
  named.flatMap(({ key, label, content }): Block[] => {
    if (!Array.isArray(content)) return [{ type: "paragraph", text: [`${label}: `, { figure: key }] }];
    return [{ type: "heading", text: label }, { type: "table", figure: key, widths: widthsOf(content) }];
  });

function slidesOf(named: NamedFigure[], title: string): Slide[] {
  const values = named.filter(({ content }) => content !== null && isValue(content));
  const slides: Slide[] = [];
  for (let first = 0; first < values.length; first += VALUES_ON_SLIDE) {
    slides.push({ type: "figures", title, items: values.slice(first, first + VALUES_ON_SLIDE).map(({ key, label }) => ({ label, value: { figure: key } })) });
  }
  for (const figure of named) {
    const { key, label, content } = figure;
    if (values.includes(figure)) continue;
    if (!Array.isArray(content)) slides.push({ type: "text", title: label, points: { figure: key } });
    else if (content.length <= SLIDE_ROWS) slides.push({ type: "table", title: label, figure: key, widths: widthsOf(content) });
    else slides.push({ type: "text", title: label, points: `This table has ${content.length} rows, and a slide has room for ${SLIDE_ROWS}. Name fewer rows to show it here.` });
  }
  return slides;
}
