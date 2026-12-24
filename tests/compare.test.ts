import { expect, test } from "vitest";
import { findDisagreement, readAmount, toExcelDate } from "../src/lib/compare.ts";

test.each([
  ["1250.00", "1,250.00"],
  ["1250.00", "$1,250.00"],
  ["1250.5", "1.250,50"],
  ["1250", "1 250"],
  ["1250", "1,250"],
  ["1.250", "1.250"],
  ["1234567", "1,234,567"],
  ["-1250.00", "(1,250.00)"],
  ["-1250.00", "1,250.00-"],
  ["-40", "\u221240"],
  ["-40", "-$40"],
  ["6", "6%"],
  ["0", "0.00"],
])("number %s agrees with %s", (value, quote) => {
  expect(findDisagreement("number", value, quote)).toBeNull();
});

test.each([
  ["1520.00", "1,250.00"],
  ["1250.00", "(1,250.00)"],
  ["-1250.00", "1,250.00"],
  ["1250.00", "n/a"],
  ["10", "10 of 12"],
  ["1,250.00", "1,250.00"],
  ["12.5", "1.25"],
])("number %s is flagged against %s", (value, quote) => {
  expect(findDisagreement("number", value, quote)).not.toBeNull();
});

test.each([
  ["2026-03-04", "04/03/2026"],
  ["2026-03-04", "4 Mar 2026"],
  ["2026-03-04", "March 4th, 2026"],
  ["2026-03-04", "04 MAR"],
  ["2026-03-04", "04/03/26"],
  ["2026-03-04", "20260304"],
])("date %s agrees with %s", (value, quote) => {
  expect(findDisagreement("date", value, quote)).toBeNull();
});

test.each([
  ["2026-03-05", "4 Mar 2026"],
  ["2026-04-04", "4 Mar 2026"],
  ["2025-03-04", "4 Mar 2026"],
  ["2026-02-30", "30 Feb 2026"],
  ["04/03/2026", "04/03/2026"],
])("date %s is flagged against %s", (value, quote) => {
  expect(findDisagreement("date", value, quote)).not.toBeNull();
});

test("text must be what is printed", () => {
  expect(findDisagreement("text", "Office Chair", "OFFICE  CHAIR")).toBeNull();
  expect(findDisagreement("text", "Office Chair", "Office Chairs")).not.toBeNull();
});

test("dates become workbook serial numbers", () => {
  expect(toExcelDate("2024-01-01")).toBe(45292);
  expect(toExcelDate("1900-03-01")).toBe(61);
  expect(toExcelDate("1899-12-31")).toBeNull();
});

test.each([
  ["1,234.50", 1234.5],
  ["1.234,50", 1234.5],
  ["(1,250)", -1250],
  ["-RM 1,250.00", -1250],
  ["S$40", 40],
  ["USD 1 250 000", 1_250_000],
  ["1,234,567", 1_234_567],
  ["0.125", 0.125],
  ["1234.567", 1234.567],
  ["0.00", 0],
])("%s is the amount %s", (text, amount) => {
  expect(readAmount(text)).toBe(amount);
});

test.each(["1.250", "1,200 Cr", "500 DR", "n/a", "5%", "10 20", "3 months", "2026-01-31", "#REF!", ""])("%s isn't clearly an amount", (text) => {
  expect(readAmount(text)).toBeNull();
});
