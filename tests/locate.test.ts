import { expect, test } from "vitest";
import { buildPageText, findQuote, placeRow, type TextRun } from "../src/lib/locate.ts";

const run = (text: string, x: number, y: number): TextRun => ({ text, x, y, width: text.length * 5, height: 10 });

test("finds a quote whatever its case and spacing", () => {
  const page = buildPageText([run("Consulting  Services", 0, 0)]);
  expect(findQuote(page, "consulting services")).toHaveLength(1);
});

test("finds a quote split across runs and marks each part", () => {
  const page = buildPageText([run("1,2", 0, 0), run("50.00", 15, 0), run("next", 80, 0)]);
  const [match] = findQuote(page, "1,250.00");
  expect(match?.boxes).toEqual([
    { x: 0, y: 0, width: 15, height: 10 },
    { x: 15, y: 0, width: 25, height: 10 },
  ]);
});

test("marks only the quoted part of a longer run", () => {
  const page = buildPageText([run("Total 40.00", 100, 0)]);
  expect(findQuote(page, "40.00")[0]?.boxes).toEqual([{ x: 130, y: 0, width: 25, height: 10 }]);
});

test.each([
  ["5", "15.00"],
  ["5", "5.50"],
  ["50", "1,250"],
  ["250.00", "1,250.00"],
  ["cat", "category"],
])("does not find %s inside %s", (quote, printed) => {
  expect(findQuote(buildPageText([run(printed, 0, 0)]), quote)).toEqual([]);
});

test("finds a number followed by a full stop, and one in a neighbouring column", () => {
  expect(findQuote(buildPageText([run("Paid 250.", 0, 0)]), "250")).toHaveLength(1);
  expect(findQuote(buildPageText([run("2", 0, 0), run("250.00", 60, 0)]), "250.00")).toHaveLength(1);
});

test("places a repeated amount on the line of its own row", () => {
  const page = buildPageText([
    run("INV-7", 0, 0),
    run("Paper", 0, 50),
    run("100.00", 100, 50),
    run("Ink", 0, 70),
    run("100.00", 100, 70),
  ]);
  const { chosen } = placeRow(["INV-7", "Ink", "100.00"].map((quote) => findQuote(page, quote)));
  expect(chosen.map((match) => match?.boxes[0]?.y)).toEqual([0, 70, 70]);
});

test("places identical rows on successive lines", () => {
  const page = buildPageText([run("Fee", 0, 50), run("10.00", 100, 50), run("Fee", 0, 70), run("10.00", 100, 70)]);
  const candidates = ["Fee", "10.00"].map((quote) => findQuote(page, quote));
  const first = placeRow(candidates);
  const second = placeRow(candidates, first.y);
  expect([first.y, second.y]).toEqual([55, 75]);
});

test("gives two columns that print the same amount their own places", () => {
  const page = buildPageText([run("Desk", 0, 50), run("40.00", 100, 50), run("40.00", 200, 50), run("40.00", 100, 70)]);
  const { chosen } = placeRow(["Desk", "40.00", "40.00"].map((quote) => findQuote(page, quote)));
  expect(chosen.map((match) => match?.boxes[0]?.x)).toEqual([0, 100, 200]);
  expect(chosen.map((match) => match?.y)).toEqual([55, 55, 55]);
});
