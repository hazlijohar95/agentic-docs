import "fake-indexeddb/auto";
import { expect, test } from "vitest";
import { deleteWorkbook, listWorkbooks, loadWorkbook, saveWorkbook } from "../src/lib/saved.ts";

const workbook = (id: string, fileName: string) => ({ id, fileName, file: new Blob([fileName]), sheet: null, documents: [], sourcedCells: [], differences: [] });

test("a workbook comes back as it was last saved", async () => {
  const first = await saveWorkbook(workbook("a", "first"), null);
  const second = await saveWorkbook(workbook("a", "second"), first.savedAt);
  expect(second.id).toBe("a");
  expect(second.savedAt).toBeGreaterThan(first.savedAt);
  expect(await loadWorkbook("a")).toMatchObject({ fileName: "second", savedAt: second.savedAt });
  expect(await listWorkbooks()).toHaveLength(1);
});

test("a tab that is behind keeps its version beside the newer one", async () => {
  const opened = await saveWorkbook(workbook("b", "opened in two tabs"), null);
  await saveWorkbook(workbook("b", "from the first tab"), opened.savedAt);
  const other = await saveWorkbook(workbook("b", "from the second tab"), opened.savedAt);
  expect(other.id).not.toBe("b");
  expect(await loadWorkbook("b")).toMatchObject({ fileName: "from the first tab" });
  expect(await loadWorkbook(other.id)).toMatchObject({ fileName: "from the second tab" });
  // From here on it saves to its own copy.
  expect((await saveWorkbook(workbook(other.id, "again"), other.savedAt)).id).toBe(other.id);
});

test("a deleted workbook is gone from the list and can't be opened", async () => {
  await saveWorkbook(workbook("c", "deleted"), null);
  await deleteWorkbook("c");
  expect((await listWorkbooks()).some(({ id }) => id === "c")).toBe(false);
  await expect(loadWorkbook("c")).rejects.toThrow("isn't saved in this browser");
});
