import "fake-indexeddb/auto";
import { expect, test } from "vitest";
import { deleteFile, listFiles, loadOutput, loadWorkbook, type SavedOutput, type SavedWorkbook, saveFile } from "../src/lib/saved.ts";

const workbook = (id: string, fileName: string): Omit<SavedWorkbook, "savedAt"> => ({ kind: "workbook", id, fileName, file: new Blob([fileName]), sheet: null, documents: [], sourcedCells: [], differences: [] });

test("a workbook comes back as it was last saved", async () => {
  const first = await saveFile(workbook("a", "first"), null);
  const second = await saveFile(workbook("a", "second"), first.savedAt);
  expect(second.id).toBe("a");
  expect(second.savedAt).toBeGreaterThan(first.savedAt);
  expect(await loadWorkbook("a")).toMatchObject({ fileName: "second", savedAt: second.savedAt });
  expect(await listFiles()).toHaveLength(1);
});

test("a tab that is behind keeps its version beside the newer one", async () => {
  const opened = await saveFile(workbook("b", "opened in two tabs"), null);
  await saveFile(workbook("b", "from the first tab"), opened.savedAt);
  const other = await saveFile(workbook("b", "from the second tab"), opened.savedAt);
  expect(other.id).not.toBe("b");
  expect(await loadWorkbook("b")).toMatchObject({ fileName: "from the first tab" });
  expect(await loadWorkbook(other.id)).toMatchObject({ fileName: "from the second tab" });
  // From here on it saves to its own copy.
  expect((await saveFile(workbook(other.id, "again"), other.savedAt)).id).toBe(other.id);
});

test("a deleted workbook is gone from the list and can't be opened", async () => {
  await saveFile(workbook("c", "deleted"), null);
  await deleteFile("c", null);
  expect((await listFiles()).some(({ id }) => id === "c")).toBe(false);
  await expect(loadWorkbook("c")).rejects.toThrow("isn't saved in this browser");
});

test("documents and slides are kept beside workbooks, and one saved before there were other kinds still opens", async () => {
  const slides: Omit<SavedOutput, "savedAt"> = { kind: "slides", id: "d", fileName: "slides", file: new Blob(["x"]), source: "a" };
  await saveFile(slides, null);
  expect(await loadOutput("d")).toMatchObject({ kind: "slides", source: "a" });
  await expect(loadWorkbook("d")).rejects.toThrow("isn't a workbook");

  const { kind: _, ...old } = workbook("e", "old");
  await saveFile(old as Omit<SavedWorkbook, "savedAt">, null);
  expect(await loadWorkbook("e")).toMatchObject({ kind: "workbook", fileName: "old" });
});
