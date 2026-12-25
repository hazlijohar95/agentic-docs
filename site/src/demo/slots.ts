import { rowsOf } from "../../../src/office/figures.ts";
import { reportOf, SAMPLE } from "./model.ts";
import { productName } from "./name.ts";
import { actuals, bars, memo, publish, slides, variance } from "./render.ts";

const publication = publish(SAMPLE);
/** The amount that the demo and the example conversation change. */
const corrected = SAMPLE.map((account) => (account.code === "4100" ? { ...account, amounts: [96_000, 71_400, 96_300] } : account));
const deck = slides(publication);
/** The slide with the totals says the most, so the demo opens on it. */
export const FIRST_SLIDE = 1;

/** What the build writes into index.html, by the name of the slot. */
export const SLOTS: Record<string, string> = {
  actuals: actuals(SAMPLE),
  variance: variance(SAMPLE),
  memo: memo(publication),
  slide: deck[FIRST_SLIDE]!,
  thumbs: deck
    .map((slide, index) => `<button type="button" class="thumb" data-slide="${index}" aria-pressed="${index === FIRST_SLIDE}" aria-label="Slide ${index + 1}"><span aria-hidden="true">${slide.replaceAll(/ data-key="\w+"/g, "")}</span></button>`)
    .join(""),
  name: productName,
  bars: bars(rowsOf(publication.figures, "fig_variances")),
  profit: String(publication.figures.fig_operating_profit_actual!.content),
  distance: String(publication.figures.fig_operating_profit_distance!.content),
  "distance-after": String(publish(corrected).figures.fig_operating_profit_distance!.content),
  marked: String(reportOf(SAMPLE).lines.filter(({ flagged }) => flagged).length),
};
