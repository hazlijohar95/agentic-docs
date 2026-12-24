/** How the app writes amounts, whether in a report, a document or on a slide. */
export const money = (value: number) => Math.round(value).toLocaleString("en-US");
export const signed = (value: number) => `${Math.round(value) > 0 ? "+" : ""}${money(value)}`;

/** How far a result is from its budget, in words. A positive variance is better than budget. */
export function distance({ variance, budget }: { variance: number; budget: number }): string {
  if (!Math.round(variance)) return "in line with budget";
  const share = budget ? `${((variance / Math.abs(budget)) * 100).toFixed(1)}%` : "no budget";
  return `${money(Math.abs(variance))} ${variance < 0 ? "worse" : "better"} than budget (${share})`;
}
