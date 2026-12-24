import type { BasisWords, Comparison } from "../jobs/job.ts";

/** How the app writes amounts, whether in a report, a document or on a slide. */
export const money = (value: number) => Math.round(value).toLocaleString("en-US");
export const signed = (value: number) => `${Math.round(value) > 0 ? "+" : ""}${money(value)}`;

/** How far a result is from what it is compared with, in words. A positive variance is better. */
export function distance({ variance, base }: Comparison, { than, none }: BasisWords): string {
  if (!Math.round(variance)) return `in line with ${than}`;
  const share = base ? `${((variance / Math.abs(base)) * 100).toFixed(1)}%` : none;
  return `${money(Math.abs(variance))} ${variance < 0 ? "worse" : "better"} than ${than} (${share})`;
}
