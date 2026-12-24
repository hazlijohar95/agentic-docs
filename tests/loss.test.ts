import { strToU8, zipSync } from "fflate";
import { expect, test } from "vitest";
import { findLoss } from "../src/lib/loss.ts";

const file = (...names: string[]) => zipSync(Object.fromEntries(names.map((name) => [name, strToU8("x")])));

test("names each kind of content that is gone or has become less", () => {
  const before = file("xl/workbook.xml", "xl/vbaProject.bin", "xl/media/image1.png", "xl/media/image2.png", "xl/comments1.xml", "xl/threadedComments/threadedComment1.xml");
  expect(findLoss(before, () => file("xl/workbook.xml", "xl/media/image1.png", "xl/comments1.xml"))).toEqual(["pictures", "comment threads", "macros"]);
});

test("content under another name isn't lost", () => {
  expect(findLoss(file("xl/pivotTables/pivotTable1.xml", "xl/charts/chart1.xml"), () => file("xl/pivotTables/pivotTableRx2.xml", "xl/charts/chart7.xml"))).toEqual([]);
});

test("a workbook without such content isn't saved to find out", () => {
  const save = () => {
    throw new Error("saved");
  };
  expect(findLoss(file("xl/workbook.xml", "docProps/app.xml", "xl/calcChain.xml"), save)).toEqual([]);
  expect(findLoss(strToU8("an old .xls file"), save)).toEqual([]);
});
