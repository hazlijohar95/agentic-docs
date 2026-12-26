import { readFileSync } from "node:fs";
import type { AddressInfo } from "node:net";
import { serve, type ServerType } from "@hono/node-server";
import { initWasm } from "@extend-ai/react-xlsx/vanilla";
import { strFromU8, strToU8, zipSync } from "fflate";
import { afterAll, beforeAll, expect, test, vi } from "vitest";
import { createApp } from "../server/app.ts";
import { readKey } from "../server/key.ts";
import type { OfficeResult, OfficeTask } from "../server/office.ts";
import { createRunner, OFFICE_WORKER } from "../server/runner.ts";
import { budgetVsActual } from "../src/jobs/budget-vs-actual.ts";
import { publishWorkbook } from "../src/jobs/publish.ts";
import { applyEdit, type Edit, type Engine, setContent, write } from "../src/lib/workbook.ts";
import { readFigures as readDocument } from "../src/office/document.ts";
import type { Rows } from "../src/office/figures.ts";
import { pack, unpack } from "../src/office/package.ts";
import { readFigures as readSlides } from "../src/office/slides.ts";

const KEY = "test-key-that-is-long-enough";
const PROFIT = "fig_operating_profit_actual";

interface Change {
  status: string;
  key: string;
  label: string;
  old: string | Rows | null;
  new: string | Rows | null;
}
interface Answer {
  code?: string;
  message?: string;
  file?: { name: string; type: string; data: string };
  linked?: number;
  differences?: Change[];
  updated?: Change[];
  changed?: { cell: string; before: unknown; after: unknown }[];
  kept?: Change[];
  warnings?: { code: string; message: string; cells: string[] }[];
}
type Form = Record<string, string | Uint8Array>;

let engine: Engine;
let server: ServerType;
let url: string;
let start: Uint8Array;
let workbook: Uint8Array;
let changed: Uint8Array;
let memo: Uint8Array;
let deck: Uint8Array;

const blank = (kind: string) => new Uint8Array(readFileSync(new URL(`../public/blank.${kind}`, import.meta.url)));
const edit = (...edits: Edit[]) => edits.reduce((bytes, change) => applyEdit(engine, bytes, change), workbook);

function formOf(fields: Form): FormData {
  const form = new FormData();
  for (const [name, value] of Object.entries(fields)) form.set(name, typeof value === "string" ? value : new File([new Uint8Array(value)], `my ${name}`));
  return form;
}

async function call(path: string, fields: Form, headers: Record<string, string> = { Authorization: `Bearer ${KEY}` }) {
  const response = await fetch(`${url}/v1/${path}`, { method: "POST", body: formOf(fields), headers });
  const answer: Answer = await response.json();
  return { status: response.status, headers: response.headers, ...answer };
}

const bytesOf = ({ file }: Answer) => new Uint8Array(Buffer.from(file!.data, "base64"));

/** Changes the XML of the memo the way Word would. */
function rewrite(file: Uint8Array, from: string | RegExp, to: string, part = "word/document.xml"): Uint8Array {
  const parts = unpack(file);
  const xml = strFromU8(parts[part]!);
  expect(xml).toMatch(from);
  return pack({ ...parts, [part]: strToU8(xml.replace(from, to)) });
}
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const LINK = new RegExp(`(<w:bookmarkStart[^>]*${PROFIT}"/>)<w:r><w:t[^>]*>107,100</w:t></w:r>(<w:bookmarkEnd[^>]*/>)`);

beforeAll(async () => {
  engine = await initWasm(readFileSync(new URL("../src/engine/duke_sheets.wasm", import.meta.url)));
  start = applyEdit(engine, blank("xlsx"), budgetVsActual.create);
  workbook = start;
  workbook = edit(...budgetVsActual.commands.map((command) => command.edit));
  changed = edit(setContent("Actuals", 1, 3, 500_000));
  const app = createApp({ key: KEY });
  await new Promise<void>((resolve) => {
    server = serve({ fetch: app.fetch, hostname: "127.0.0.1", port: 0 }, () => resolve());
  });
  url = `http://127.0.0.1:${(server.address() as AddressInfo).port}`;
  const files = await Promise.all(["docx", "pptx"].map((format) => call("create", { workbook, format })));
  [memo, deck] = files.map(bytesOf) as [Uint8Array, Uint8Array];
});
afterAll(() => void server.close());

test("creates a memo and slides that show what the workbook says", async () => {
  const { figures } = publishWorkbook(engine, workbook, "my workbook").publication;
  for (const [format, read] of [["docx", readDocument], ["pptx", readSlides]] as const) {
    const answer = await call("create", { workbook, format });
    expect(answer.status).toBe(200);
    expect(answer.headers.get("cache-control")).toBe("no-store");
    expect(answer.file!.name).toMatch(new RegExp(`\\.${format}$`));
    const shown = read(bytesOf(answer));
    expect(answer.linked).toBe(shown.length);
    expect(new Map(shown).get(PROFIT)).toBe("107,100");
    for (const [key, content] of shown) expect(JSON.stringify(content)).toBe(JSON.stringify(figures[key]!.content));
  }
});

test("compares both kinds of files and gives the old and the new value", async () => {
  for (const file of [memo, deck]) {
    expect(await call("compare", { workbook, file })).toMatchObject({ status: 200, differences: [] });
    const { differences } = await call("compare", { workbook: changed, file });
    expect(differences).toContainEqual({ status: "outdated", key: PROFIT, label: "Operating profit", old: "107,100", new: "195,100" });
  }
});

test("updates both kinds of files and says what it wrote", async () => {
  for (const [file, read] of [[memo, readDocument], [deck, readSlides]] as const) {
    const answer = await call("update", { workbook: changed, file });
    expect(answer).toMatchObject({ status: 200, kept: [], file: { name: "my file" } });
    expect(answer.updated!.map(({ key }) => key)).toContain(PROFIT);
    expect(new Map(read(bytesOf(answer))).get(PROFIT)).toBe("195,100");
    expect((await call("compare", { workbook: changed, file: bytesOf(answer) })).differences).toEqual([]);
  }
});

test.each([
  ["typed over", `$1$2${run("999")}`, /999/],
  // This is what Word itself does: the link is gone.
  ["typed over in Word", run("999"), /999/],
  ["partly typed over", `${run("999")}$1${run(",100")}$2`, /999.*,100/s],
  ["changed with tracked changes", `$1${run("107,")}<w:ins w:id="90" w:author="A">${run("999")}</w:ins><w:del w:id="91" w:author="A"><w:r><w:delText>100</w:delText></w:r></w:del>$2`, /107,.*999.*100/s],
  ["split over two paragraphs", `$1${run("107")}</w:p><w:p>${run(",100")}$2`, /107<.*,100/s],
])("a figure that was %s is reported and left alone", async (_how, replacement, still) => {
  const file = rewrite(memo, LINK, replacement);
  const { differences } = await call("compare", { workbook: changed, file });
  expect(differences).toContainEqual({ status: "edited", key: PROFIT, label: "Operating profit", old: null, new: "195,100" });
  const answer = await call("update", { workbook: changed, file });
  expect(answer.kept!.map(({ key, status }) => [key, status])).toEqual([[PROFIT, "edited"]]);
  expect(answer.updated!.length).toBeGreaterThan(3);
  const xml = strFromU8(unpack(bytesOf(answer))["word/document.xml"]!);
  const from = xml.indexOf("Operating profit: ");
  const paragraph = xml.slice(from, xml.indexOf("That is", from));
  expect(paragraph).toMatch(still);
  expect(paragraph).not.toContain("195,100");
});

test("a table with other columns or tracked changes is reported and left alone", async () => {
  const cell = "<w:tc><w:p><w:r><w:t>Owner</w:t></w:r></w:p></w:tc></w:tr>";
  const tracked = '<w:ins w:id="95" w:author="A"><w:r><w:t>107,100</w:t></w:r></w:ins>';
  for (const file of [rewrite(memo, /<\/w:tr>/, cell), rewrite(memo, /<w:r><w:t[^>]*>107,100<\/w:t><\/w:r>(?=<\/w:p><\/w:tc>)/, tracked)]) {
    const { kept, updated } = await call("update", { workbook: changed, file });
    expect(kept!.map(({ key, status }) => [key, status])).toEqual([["fig_totals", "edited"]]);
    expect(updated!.map(({ key }) => key)).toContain(PROFIT);
  }
});

test("a figure the workbook no longer has keeps its text and is reported", async () => {
  const renamed = edit((workbook) => write(workbook.getSheetByName("Variance"), 14, 1, "Net result"));
  const answer = await call("update", { workbook: renamed, file: memo });
  expect(answer.kept).toContainEqual({ status: "missing", key: PROFIT, label: "operating profit actual", old: "107,100", new: null });
  expect(new Map(readDocument(bytesOf(answer))).get(PROFIT)).toBe("107,100");
});

test("a workbook without a job, a finished report or an amount gets a clear error", async () => {
  expect(await call("create", { workbook: blank("xlsx"), format: "docx" })).toMatchObject({ status: 422, code: "unknown_job" });
  expect(await call("create", { workbook: start, format: "docx" })).toMatchObject({ status: 422, code: "no_report", message: expect.stringContaining("Compare actuals with budget") });
  // Text among the amounts makes the totals an error, which reads as 0.
  const text = edit(setContent("Actuals", 1, 3, "n/a"));
  for (const [path, more] of [["create", { format: "docx" }], ["compare", { file: memo }], ["update", { file: memo }]] as const) {
    expect(await call(path, { workbook: text, ...more })).toMatchObject({ status: 422, code: "unreliable_report", message: "Variance!D2 should hold an amount for Subscriptions, but it says #VALUE!." });
  }
  const twice = edit((workbook) => write(workbook.getSheetByName("Variance"), 13, 1, "Total revenue"));
  expect(await call("create", { workbook: twice, format: "docx" })).toMatchObject({ status: 422, code: "unreliable_report" });
});

test("warns about results that differ from the saved ones, or that can't be compared", async () => {
  const sheet = Object.entries(unpack(workbook)).find(([name, part]) => name.startsWith("xl/worksheets/") && strFromU8(part).includes("SUMPRODUCT"))![0];
  const [wrong, none] = [rewrite(workbook, "<v>1261700</v>", "<v>1261701</v>", sheet), rewrite(workbook, "<v>1261700</v>", "", sheet)];
  const codes = ({ warnings }: Answer) => warnings!.map(({ code, cells }) => [code, cells[0]]);
  const differs = await call("create", { workbook: wrong, format: "docx" });
  expect(codes(differs)).toContainEqual(["differs_from_saved", "Variance!D2"]);
  expect(differs.warnings![0]!.message).toContain("was saved as 1261701 and is 1261700 here");
  expect(codes(await call("create", { workbook: none, format: "docx" }))).toContainEqual(["not_compared", "Variance!D2"]);
  const forecast = edit((workbook) => write(workbook.getSheetByName("Inputs"), 9, 0, "=SUMX2PY2(B6:B7,B6:B7)"));
  expect(codes(await call("create", { workbook: forecast, format: "docx" }))).toContainEqual(["can_differ_from_excel", "Inputs!A10"]);
  expect(codes(await call("compare", { workbook, file: memo }))).toContainEqual(["check_failed", "Actuals!B11"]);
});

test("files that are damaged, of another type or without links are refused", async () => {
  const bad = strToU8("not an Office file");
  const damaged = memo.slice(0, memo.length - 200);
  const cases = [
    ["create", { workbook: bad, format: "docx" }, 415, "wrong_file_type"],
    ["create", { workbook: memo, format: "docx" }, 415, "wrong_file_type"],
    ["compare", { workbook, file: workbook }, 415, "wrong_file_type"],
    ["compare", { workbook, file: zipSync({ "a.txt": bad }) }, 415, "wrong_file_type"],
    ["compare", { workbook, file: damaged }, 422, "unreadable_file"],
    ["update", { workbook, file: rewrite(memo, "<w:body>", "<w:body><w:oops>") }, 422, "unreadable_file"],
    ["compare", { workbook, file: blank("docx") }, 422, "no_linked_figures"],
    ["update", { workbook, file: blank("pptx") }, 422, "no_linked_figures"],
    ["create", { workbook, format: "pdf" }, 400, "invalid_request"],
    ["create", { format: "docx" }, 400, "invalid_request"],
    ["compare", { workbook }, 400, "invalid_request"],
    ["delete", { workbook }, 404, "not_found"],
  ] as const;
  const answers = await inTurn(cases, ([path, fields]) => call(path, fields));
  expect(answers.map(({ status, code }) => [status, code])).toEqual(cases.map(([, , status, code]) => [status, code]));
  const json = await fetch(`${url}/v1/create`, { method: "POST", body: "{}", headers: { Authorization: `Bearer ${KEY}`, "Content-Type": "application/json" } });
  expect(json.status).toBe(400);
});

test("changes any workbook and says what became different", async () => {
  const operations = [{ do: "write", at: "Actuals!D2", rows: [[500_000]] }, { do: "insert", lines: "Actuals!3:3" }];
  const answer = await call("change", { workbook, operations: JSON.stringify(operations) });
  expect(answer).toMatchObject({ status: 200, file: { name: "my workbook" } });
  expect(answer.changed).toEqual(expect.arrayContaining([expect.objectContaining({ cell: "Actuals!D2", after: 500_000 })]));
  const file = new Uint8Array(Buffer.from(answer.file!.data, "base64"));
  expect(publishWorkbook(engine, file, "Book.xlsx").publication.figures[PROFIT]!.content).toBe(publishWorkbook(engine, changed, "Book.xlsx").publication.figures[PROFIT]!.content);
  for (const wrong of ["", "{}", "[]", '[{"do":"dance"}]', '[{"do":"write","at":"Nowhere!A1","rows":[[1]]}]']) {
    expect(await call("change", { workbook, operations: wrong })).toMatchObject({ status: 400, code: "invalid_request" });
  }
});

test("zip bombs and files that are too large are refused", async () => {
  const bomb = zipSync({ "word/document.xml": new Uint8Array(101 * 1024 * 1024) });
  expect(bomb.length).toBeLessThan(200_000);
  expect(await call("compare", { workbook, file: bomb })).toMatchObject({ status: 413, code: "too_large" });
  const many = zipSync(Object.fromEntries(Array.from({ length: 5_001 }, (_, index) => [`${index}`, new Uint8Array()])));
  expect(await call("compare", { workbook, file: many })).toMatchObject({ status: 413, code: "too_large" });
  expect(await call("compare", { workbook, file: new Uint8Array(20 * 1024 * 1024 + 1) })).toMatchObject({ status: 413, code: "too_large" });
});

test("nothing works without the access key", async () => {
  const ask = vi.fn();
  for (const headers of [{}, { Authorization: "Bearer wrong-key-that-is-long-enough" }, { Authorization: `Basic ${btoa(`me:${KEY}`)}` }]) {
    const { status, code, headers: sent } = await call("create", { workbook, format: "docx" }, headers as Record<string, string>);
    expect([status, code, sent.get("www-authenticate"), sent.get("cache-control")]).toEqual([401, "unauthorized", "Bearer", "no-store"]);
  }
  const app = createApp({ key: KEY, model: { ask, recipient: "Test" } });
  expect((await app.request("/api/extract", { method: "POST" })).status).toBe(401);
  expect((await app.request("/")).headers.get("www-authenticate")).toContain("Basic");
  expect((await app.request("/", { headers: { Authorization: `Basic ${btoa(`me:${KEY}`)}` } })).status).toBe(404);
  expect((await app.request("/health")).status).toBe(200);
  expect((await app.request("/api/assistant", { method: "POST" })).status).toBe(401);
  expect((await app.request("/api/server")).status).toBe(401);
  expect(ask).not.toHaveBeenCalled();

  const off = await createApp().request("/v1/create", { method: "POST", body: formOf({ workbook, format: "docx" }) });
  expect(off.status).toBe(503);
  expect(await off.json()).toMatchObject({ code: "access_not_configured" });
});

test("a key that is easy to guess is refused", () => {
  expect(readKey("")).toBeNull();
  expect(readKey(` ${KEY} `)).toBe(KEY);
  expect(() => readKey("secret")).toThrow("at least 24");
});

test("a workbook that takes too long is stopped, and the next one still works", async () => {
  const slow = edit((workbook) => {
    // Every cell adds up a million products.
    for (let row = 0; row < 200; row += 1) write(workbook.getSheetByName("Inputs"), 20 + row, 0, "=1");
  });
  const heavy = rewriteFormula(slow, "SUMPRODUCT((ROW($1:$1000000)*1)*(ROW($1:$1000000)*1))");
  const once = createRunner<OfficeTask, OfficeResult>(OFFICE_WORKER, { timeout: 1_500, atOnce: 1, waiting: 1 });
  const [stopped, next, refused] = await Promise.allSettled([
    once({ action: "create", workbookName: "Book.xlsx", workbook: heavy, format: "docx" }),
    once({ action: "create", workbookName: "Book.xlsx", workbook, format: "docx" }),
    once({ action: "create", workbookName: "Book.xlsx", workbook, format: "docx" }),
  ]);
  expect(stopped).toMatchObject({ status: "rejected", reason: { code: "too_complex" } });
  expect(next).toMatchObject({ status: "fulfilled", value: { file: { format: "docx" } } });
  expect(refused).toMatchObject({ status: "rejected", reason: { code: "busy" } });
});

test("a formula that fills the memory is stopped", async () => {
  const placeholder = edit((workbook) => write(workbook.getSheetByName("Inputs"), 20, 0, "=1"));
  const heavy = rewriteFormula(placeholder, 'LEN(REDUCE("x",SEQUENCE(40),LAMBDA(a,b,a&amp;a)))');
  expect(await call("create", { workbook: heavy, format: "docx" })).toMatchObject({ status: 422, code: "too_complex" });
  expect((await call("create", { workbook, format: "docx" })).status).toBe(200);
});

function rewriteFormula(file: Uint8Array, formula: string): Uint8Array {
  const parts = unpack(file);
  for (const [name, part] of Object.entries(parts)) if (name.startsWith("xl/worksheets/")) parts[name] = strToU8(strFromU8(part).replaceAll("<f>1</f>", `<f>${formula}</f>`));
  return pack(parts);
}

async function inTurn<T, R>(items: readonly T[], work: (item: T) => Promise<R>): Promise<R[]> {
  const results: R[] = [];
  for (const item of items) results.push(await work(item));
  return results;
}
