import { expect, test } from "vitest";
import { budgetVsActual } from "../src/jobs/budget-vs-actual.ts";
import { search } from "../src/lib/search.ts";

const find = (query: string) => search(budgetVsActual.commands, query).map(({ id }) => id);

test("finds features by title, synonym, part of a word and question", () => {
  expect(find("compare")).toEqual(["compare"]);
  expect(find("commentary")).toEqual(["comments"]);
  expect(find("expl")).toEqual(["comments"]);
  expect(find("why are we over budget")).toEqual(["compare", "comments"]);
});

test("returns everything for nothing and nothing for unknown or filler words", () => {
  expect(find(" ")).toHaveLength(budgetVsActual.commands.length);
  expect(find("payroll")).toEqual([]);
  expect(find("can you")).toEqual([]);
});
