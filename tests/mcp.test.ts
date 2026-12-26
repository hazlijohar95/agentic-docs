import { chmodSync, existsSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, realpathSync, rmSync, statSync, utimesSync, symlinkSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { Client } from "@modelcontextprotocol/client";
import { StdioClientTransport } from "@modelcontextprotocol/client/stdio";
import { initWasm } from "@extend-ai/react-xlsx/vanilla";
import { afterAll, beforeAll, beforeEach, expect, test, vi } from "vitest";
import { budgetVsActual } from "../src/jobs/budget-vs-actual.ts";
import { applyEdit, setContent } from "../src/lib/workbook.ts";
import { readFigures as readDocument } from "../src/office/document.ts";
import { readFigures as readSlides } from "../src/office/slides.ts";

// Every call starts a thread with its own engine, which takes far longer on a busy build machine.
vi.setConfig({ testTimeout: 30_000, hookTimeout: 30_000 });

const PROFIT = "fig_operating_profit_actual";
const server = fileURLToPath(new URL("../server/mcp.ts", import.meta.url));

let root: string;
let folder: string;
let client: Client;

const at = (name: string) => join(folder, name);
const profitIn = (name: string) => new Map((name.endsWith("docx") ? readDocument : readSlides)(new Uint8Array(readFileSync(at(name))))).get(PROFIT);

async function connect(mode: "auto" | "legacy") {
  const connected = new Client({ name: "test", version: "1.0.0" }, { versionNegotiation: { mode } });
  await connected.connect(new StdioClientTransport({ command: process.execPath, args: [server, folder] }));
  return connected;
}

async function call(name: string, args: Record<string, string>) {
  const { content, isError = false } = await client.callTool({ name, arguments: args });
  const [first] = content;
  if (first?.type !== "text") throw new Error("The answer has no text.");
  return { isError, text: first.text, answer: isError ? null : JSON.parse(first.text) };
}

beforeAll(async () => {
  root = realpathSync(mkdtempSync(join(tmpdir(), "agentic-docs-")));
  folder = join(root, "work");
  mkdirSync(folder);
  const engine = await initWasm(readFileSync(new URL("../src/engine/duke_sheets.wasm", import.meta.url)));
  const blank = new Uint8Array(readFileSync(new URL("../public/blank.xlsx", import.meta.url)));
  const workbook = [budgetVsActual.create, ...budgetVsActual.commands.map(({ edit }) => edit)].reduce<Uint8Array>((bytes, edit) => applyEdit(engine, bytes, edit), blank);
  writeFileSync(at("before.xlsx"), workbook);
  writeFileSync(at("after.xlsx"), applyEdit(engine, workbook, setContent("Actuals", 1, 3, 500_000)));
  writeFileSync(join(root, "outside.xlsx"), workbook);
  client = await connect("auto");
});
afterAll(async () => {
  await client?.close();
  rmSync(root, { recursive: true, force: true });
});
beforeEach(() => {
  for (const name of readdirSync(folder)) if (!name.endsWith(".xlsx")) rmSync(at(name));
});

test.each([["auto", "modern"], ["legacy", "legacy"]] as const)("a client that connects as %s gets the tools", async (mode, era) => {
  const other = await connect(mode);
  expect(other.getProtocolEra()).toBe(era);
  expect(other.getInstructions()).toContain(folder);
  const { tools } = await other.listTools();
  expect(tools.map(({ name, annotations }) => [name, annotations?.readOnlyHint, annotations?.destructiveHint])).toEqual([
    ["list_files", true, undefined],
    ["read_spreadsheet", true, undefined],
    ["start_comparison", false, false],
    ["import_accounts", false, true],
    ["write_accounts", false, true],
    ["compare_accounts", false, true],
    ["read_report", true, undefined],
    ["set_cells", false, true],
    ["name_figure", false, true],
    ["create_document", false, false],
    ["compare_document", true, undefined],
    ["update_document", false, true],
  ]);
  await other.close();
});

test.each(["memo.docx", "slides.pptx"])("creates, compares and updates %s on disk", async (name) => {
  const created = await call("create_document", { workbook: "before.xlsx", save_as: name });
  expect(created.answer).toMatchObject({ saved: at(name) });
  expect(profitIn(name)).toBe("107,100");
  chmodSync(at(name), 0o640);

  const file = at(name);
  expect((await call("compare_document", { workbook: "before.xlsx", file })).answer).toMatchObject({ linked: created.answer.linked, differences: [] });
  const difference = { status: "outdated", key: PROFIT, label: "Operating profit", old: "107,100", new: "195,100" };
  expect((await call("compare_document", { workbook: "after.xlsx", file })).answer.differences).toContainEqual(difference);
  expect(profitIn(name)).toBe("107,100");

  const updated = await call("update_document", { workbook: "after.xlsx", file });
  expect(updated.answer).toMatchObject({ saved: file, kept: [] });
  expect(updated.answer.updated).toContainEqual(difference);
  expect(profitIn(name)).toBe("195,100");
  expect(statSync(file).mode & 0o777).toBe(0o640);

  const { mtimeMs } = statSync(file);
  expect((await call("update_document", { workbook: "after.xlsx", file })).answer).toMatchObject({ saved: null, updated: [] });
  expect(statSync(file).mtimeMs).toBe(mtimeMs);
  expect(readdirSync(folder).sort()).toEqual(["after.xlsx", "before.xlsx", name].sort());
});

test("never overwrites a file when creating one", async () => {
  writeFileSync(at("memo.docx"), "mine");
  expect(await call("create_document", { workbook: "before.xlsx", save_as: "memo.docx" })).toMatchObject({ isError: true, text: expect.stringContaining("already exists") });
  expect(readFileSync(at("memo.docx"), "utf8")).toBe("mine");
});

test("lists the files it can use, newest first, without those outside its folders", async () => {
  mkdirSync(at("2026"));
  writeFileSync(at("2026/actuals.CSV"), "a");
  for (const name of ["memo.docx", "notes.txt", ".hidden.csv", "~$memo.docx"]) writeFileSync(at(name), "a");
  symlinkSync(join(root, "outside.xlsx"), at("link.csv"));
  utimesSync(at("memo.docx"), new Date(), new Date(Date.now() + 60_000));
  try {
    const [listed] = (await call("list_files", {})).answer.folders;
    expect(listed).toMatchObject({ folder, notListed: 0, folders: [at("2026")] });
    expect(listed.files[0].path).toBe(at("memo.docx"));
    expect(listed.files.map(({ path }: { path: string }) => path).sort()).toEqual([at("after.xlsx"), at("before.xlsx"), at("memo.docx")]);
    expect((await call("list_files", { folder: "2026" })).answer.folders[0].files).toMatchObject([{ path: at("2026/actuals.CSV") }]);
    expect(await call("list_files", { folder: ".." })).toMatchObject({ isError: true, text: expect.stringContaining("outside the folders") });
  } finally {
    rmSync(at("2026"), { recursive: true });
    rmSync(at("link.csv"));
  }
});

test("stays inside its folders, also through links", async () => {
  symlinkSync(root, at("up"));
  for (const path of ["../outside.xlsx", join(root, "outside.xlsx"), "up/outside.xlsx"]) {
    expect(await call("create_document", { workbook: path, save_as: "memo.docx" })).toMatchObject({ isError: true, text: expect.stringContaining("outside the folders") });
  }
  for (const path of ["../memo.docx", "up/memo.docx"]) {
    expect(await call("create_document", { workbook: "before.xlsx", save_as: path })).toMatchObject({ isError: true, text: expect.stringContaining("outside the folders") });
  }
  expect(existsSync(join(root, "memo.docx"))).toBe(false);
});

test("leaves a file alone that is open in Office or read-only", async () => {
  await call("create_document", { workbook: "before.xlsx", save_as: "memo.docx" });
  writeFileSync(at("~$memo.docx"), "");
  expect(await call("update_document", { workbook: "after.xlsx", file: "memo.docx" })).toMatchObject({ isError: true, text: expect.stringContaining("open in Word") });
  rmSync(at("~$memo.docx"));
  chmodSync(at("memo.docx"), 0o440);
  expect((await call("update_document", { workbook: "after.xlsx", file: "memo.docx" })).isError).toBe(true);
  expect(profitIn("memo.docx")).toBe("107,100");
});

test("explains what is wrong with a request", async () => {
  const wrong = [
    [{ workbook: "before.xlsx", save_as: "memo.pdf" }, "has to end in .docx"],
    [{ workbook: "missing.xlsx", save_as: "memo.docx" }, "no such file"],
  ] as const;
  for (const [args, message] of wrong) expect(await call("create_document", args)).toMatchObject({ isError: true, text: expect.stringContaining(message) });
  expect(await call("compare_document", { workbook: "before.xlsx", file: "after.xlsx" })).toMatchObject({ isError: true, text: expect.stringContaining("Word document") });
});
