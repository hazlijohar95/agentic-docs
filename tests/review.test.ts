import { expect, test } from "vitest";
import type { ExtractedCell, ExtractedTable } from "../shared/extraction.ts";
import { buildPageText } from "../src/lib/locate.ts";
import { countStatuses, reviewTable } from "../src/lib/review.ts";

const cell = (value: string | null, quote = value, change: Partial<ExtractedCell> = {}): ExtractedCell => ({
  value,
  quote,
  page: value === null ? null : 1,
  uncertain: false,
  ...change,
});

const table = (...rows: ExtractedCell[][]): ExtractedTable => ({
  name: "Lines",
  columns: [
    { name: "Item", kind: "text" },
    { name: "Amount", kind: "number" },
  ],
  rows: rows.map((cells) => ({ cells })),
});

const page = buildPageText([
  { text: "Paper", x: 0, y: 50, width: 25, height: 10 },
  { text: "1,250.00", x: 100, y: 50, width: 40, height: 10 },
]);

test("a value that is printed on the page is matched", () => {
  const { rows } = reviewTable(table([cell("Paper"), cell("1250.00", "1,250.00")]), [page]);
  expect(rows[0]?.map((item) => [item?.status, item?.boxes.length])).toEqual([["matched", 1], ["matched", 1]]);
});

test.each([
  ["misread", cell("1520.00", "1,250.00"), /differs/],
  ["invented", cell("99.00", "99.00"), /not found on page 1/],
  ["uncertain", cell("1250.00", "1,250.00", { uncertain: true }), /unsure/],
  ["on a page that does not exist", cell("1250.00", "1,250.00", { page: 4 }), /No source page/],
  ["without a quote", cell("1250.00", null), /No source text/],
])("a value that is %s is flagged", (_name, amount, reason) => {
  const { rows } = reviewTable(table([cell("Paper"), amount]), [page]);
  expect(rows[0]?.[1]).toMatchObject({ status: "check", reason: expect.stringMatching(reason) });
});

test("a value from a scanned page is never reported as matched", () => {
  const { rows } = reviewTable(table([cell("Paper"), cell("1250.00", "1,250.00")]), [null]);
  expect(rows[0]?.map((item) => item?.status)).toEqual(["unread", "unread"]);
});

test("a row with missing values is flagged, not shifted silently", () => {
  const { rows } = reviewTable(table([cell("Paper")]), [page]);
  expect(rows[0]).toMatchObject([{ status: "check", reason: expect.stringMatching(/1 values for 2 columns/) }, null]);
});

test("excluded columns do not count", () => {
  const reviewed = reviewTable(table([cell("Paper"), cell("99.00", "99.00")]), [page]);
  reviewed.columns[1]!.included = false;
  expect(countStatuses(reviewed)).toEqual({ matched: 1, check: 0, unread: 0 });
});
