import { z } from "zod";

export const MAX_FILE_BYTES = 20 * 1024 * 1024;

export const MEDIA_TYPES = ["application/pdf", "image/png", "image/jpeg", "image/webp", "image/gif"] as const;
export type MediaType = (typeof MEDIA_TYPES)[number];

export function isMediaType(type: string): type is MediaType {
  return MEDIA_TYPES.some((known) => known === type);
}

const Cell = z.object({
  value: z.string().nullable().describe("The value to put in the sheet, or null when the document has none."),
  page: z.number().int().nullable().describe("1-based page the value was read from, or null when value is null."),
  quote: z.string().nullable().describe("The value exactly as printed on that page, or null when value is null."),
  uncertain: z.boolean().describe("True when the reading or its column could be wrong."),
});

const Column = z.object({
  name: z.string(),
  kind: z.enum(["text", "number", "date"]),
});

const Table = z.object({
  name: z.string(),
  columns: z.array(Column),
  rows: z.array(z.object({ cells: z.array(Cell).describe("One cell per column, in column order.") })),
});

export const Extraction = z.object({ tables: z.array(Table) });

export type ExtractedCell = z.infer<typeof Cell>;
export type ColumnKind = z.infer<typeof Column>["kind"];
export type ExtractedTable = z.infer<typeof Table>;
export type Extraction = z.infer<typeof Extraction>;

/** One line of the newline-delimited JSON that /api/extract streams back. */
export const ExtractEvent = z.discriminatedUnion("type", [
  z.object({ type: z.literal("progress"), rows: z.number() }),
  z.object({ type: z.literal("done"), extraction: Extraction }),
  z.object({ type: z.literal("error"), message: z.string() }),
]);
export type ExtractEvent = z.infer<typeof ExtractEvent>;
