import type { ColumnKind, ExtractedCell, ExtractedTable } from "../../shared/extraction.ts";
import { findDisagreement } from "./compare.ts";
import { type Box, findQuote, type PageText, placeRow } from "./locate.ts";

/**
 * matched: the quote is printed on the page and the value agrees with it.
 * check: a person should look, for the reason given.
 * unread: the page is an image, so code can't compare the value with it.
 */
export type CellStatus = "matched" | "check" | "unread";

export interface ReviewCell {
  value: string;
  quote: string;
  page: number;
  boxes: Box[];
  status: CellStatus;
  reason: string | null;
}

export interface ReviewColumn {
  name: string;
  kind: ColumnKind;
  included: boolean;
}

export interface ReviewTable {
  name: string;
  columns: ReviewColumn[];
  rows: (ReviewCell | null)[][];
}

/** Checks every extracted cell against the document's own text. `pages` holds null for a page without a text layer. */
export function reviewTable(table: ExtractedTable, pages: (PageText | null)[]): ReviewTable {
  let previous = { page: 0, y: -Infinity };
  const rows = table.rows.map(({ cells }) => {
    const misaligned =
      cells.length === table.columns.length ? null : `This row came back with ${cells.length} values for ${table.columns.length} columns.`;
    const aligned = table.columns.map((_, index) => cells[index]);

    const candidates = aligned.map((cell) => {
      const page = cell?.page ? pages[cell.page - 1] : null;
      return page && cell?.quote ? findQuote(page, cell.quote) : [];
    });
    // Cells of one row can come from different pages, and lines are only comparable within a page.
    const chosen = new Map<number, ReturnType<typeof placeRow>["chosen"][number]>();
    for (const page of new Set(aligned.map((cell) => cell?.page))) {
      if (!page) continue;
      const indexes = aligned.flatMap((cell, index) => (cell?.page === page ? [index] : []));
      const placed = placeRow(indexes.map((index) => candidates[index]!), previous.page === page ? previous.y : undefined);
      indexes.forEach((index, position) => chosen.set(index, placed.chosen[position]));
      if (placed.y !== undefined && page >= previous.page) previous = { page, y: placed.y };
    }

    return aligned.map((cell, index) =>
      reviewCell(cell, table.columns[index]!.kind, pages, chosen.get(index)?.boxes ?? [], misaligned),
    );
  });
  return { name: table.name, columns: table.columns.map((column) => ({ ...column, included: true })), rows };
}

function reviewCell(
  cell: ExtractedCell | undefined,
  kind: ColumnKind,
  pages: (PageText | null)[],
  boxes: Box[],
  misaligned: string | null,
): ReviewCell | null {
  if (!cell || cell.value === null || cell.value.trim() === "") return null;
  const quote = cell.quote ?? "";
  const page = cell.page ?? 0;
  const known = page >= 1 && page <= pages.length;
  const hasText = known && pages[page - 1] !== null;

  let reason = misaligned;
  if (!reason && !known) reason = "No source page was given.";
  if (!reason && !quote) reason = "No source text was given.";
  if (!reason && hasText && !boxes.length) reason = `This text was not found on page ${page}.`;
  reason ??= findDisagreement(kind, cell.value, quote);
  if (!reason && cell.uncertain) reason = "Claude was unsure about this value.";

  const status = reason ? "check" : hasText ? "matched" : "unread";
  return { value: cell.value, quote, page: known ? page : 1, boxes, status, reason };
}

export function countStatuses(table: ReviewTable): Record<CellStatus, number> {
  const counts: Record<CellStatus, number> = { matched: 0, check: 0, unread: 0 };
  for (const row of table.rows) {
    row.forEach((cell, index) => {
      if (cell && table.columns[index]!.included) counts[cell.status] += 1;
    });
  }
  return counts;
}
