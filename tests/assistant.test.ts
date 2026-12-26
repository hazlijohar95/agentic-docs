import { readFileSync } from "node:fs";
import { initWasm } from "@extend-ai/react-xlsx/vanilla";
import { afterEach, expect, test, vi } from "vitest";
import { z } from "zod";
import { converse, NEW_CONVERSATION, type Tools, TurnError } from "../src/ai/assistant.ts";
import { claude } from "../src/ai/claude.ts";
import { extractTables } from "../src/ai/connect.ts";
import type { AskModel, Message, ModelRequest, Reply } from "../src/ai/model.ts";
import { listModels, openai } from "../src/ai/openai.ts";
import { describeChanges, describeWorkbook, readForModel } from "../src/ai/outline.ts";
import { SERVICES, loadSettings, type ModelSettings, recipient, refuseSettings, saveSettings } from "../src/ai/settings.ts";
import { budgetVsActual } from "../src/jobs/budget-vs-actual.ts";
import { previewOperations, runOperations } from "../src/jobs/operations.ts";
import { parseCells, readNamedFigures } from "../src/lib/named-figures.ts";
import { applyEdit } from "../src/lib/workbook.ts";

const engine = await initWasm(readFileSync("src/engine/duke_sheets.wasm"));
const blank = new Uint8Array(readFileSync("public/blank.xlsx"));

afterEach(() => {
  vi.unstubAllGlobals();
  vi.unstubAllEnvs();
});

const signal = new AbortController().signal;
const request = (change: Partial<ModelRequest> = {}): ModelRequest => ({ system: "Be brief.", messages: [{ role: "user", text: "Hi" }], signal, ...change });

/** Answers each request with the next list of events, and keeps what was sent. */
function stubService(...answers: (object[] | Response)[]) {
  const sent: { url: string; headers: Headers; body: Record<string, unknown> }[] = [];
  vi.stubGlobal("fetch", async (url: string | URL, init?: RequestInit) => {
    sent.push({ url: String(url), headers: new Headers(init?.headers), body: z.record(z.string(), z.unknown()).parse(JSON.parse(String(init?.body))) });
    const answer = answers[Math.min(sent.length, answers.length) - 1]!;
    if (answer instanceof Response) return answer;
    const text = answer.map((event) => `${"type" in event ? `event: ${event.type}\n` : ""}data: ${JSON.stringify(event)}\n\n`).join("");
    // Cut in the middle of a line and of a character, as a network does.
    const bytes = new TextEncoder().encode(`${text}data: [DONE]\n\n`);
    const cuts = Array.from({ length: Math.ceil(bytes.length / 7) }, (_, index) => bytes.slice(index * 7, index * 7 + 7));
    const body = new ReadableStream({ start: (stream) => (cuts.forEach((cut) => stream.enqueue(cut)), stream.close()) });
    return new Response("type" in answer[0]! ? text : body, { headers: { "content-type": "text/event-stream" } });
  });
  return sent;
}

const claudeAnswer = (reason: string, ...blocks: { type: string; text?: string; input?: string }[]) => [
  { type: "message_start", message: { id: "m", type: "message", role: "assistant", model: "x", content: [], stop_reason: null, usage: { input_tokens: 1, output_tokens: 1 } } },
  ...blocks.flatMap(({ type, text, input }, index) => [
    { type: "content_block_start", index, content_block: type === "tool_use" ? { type, id: `t${index}`, name: "read_cells", input: {} } : type === "thinking" ? { type, thinking: "", signature: "" } : { type, text: "" } },
    { type: "content_block_delta", index, delta: type === "tool_use" ? { type: "input_json_delta", partial_json: input } : type === "thinking" ? { type: "signature_delta", signature: "sig" } : { type: "text_delta", text } },
    { type: "content_block_stop", index },
  ]),
  { type: "message_delta", delta: { stop_reason: reason }, usage: { output_tokens: 1 } },
  { type: "message_stop" },
];

test("Claude: calls a tool, and its answer goes back unchanged", async () => {
  const sent = stubService(claudeAnswer("tool_use", { type: "thinking" }, { type: "text", text: "Let me look." }, { type: "tool_use", input: '{"cells":"Sales!A1"}' }), claudeAnswer("end_turn", { type: "text", text: "Done." }));
  const ask = claude({ apiKey: "mine", model: "claude-sonnet-5-6" });
  const tools = [{ name: "read_cells", description: "Reads.", schema: { type: "object", properties: {} } }];
  const reply = await ask(request({ tools }));
  expect(reply).toMatchObject({ text: "Let me look.", calls: [{ id: "t2", name: "read_cells", input: { cells: "Sales!A1" } }] });
  await ask(request({ tools, messages: [{ role: "user", text: "Hi" }, { role: "assistant", reply }, { role: "user", results: [{ id: "t2", content: "A1 5", failed: false }] }] }));
  expect(sent[0]!.headers.get("authorization")).toBe("Bearer mine");
  expect(sent[1]!.body).toMatchObject({
    model: "claude-sonnet-5-6",
    messages: [
      { role: "user" },
      { role: "assistant", content: [{ type: "thinking", signature: "sig" }, { type: "text", text: "Let me look." }, { type: "tool_use", id: "t2", input: { cells: "Sales!A1" } }] },
      { role: "user", content: [{ type: "tool_result", tool_use_id: "t2", content: "A1 5" }] },
    ],
  });
});

test("Claude: an answer that broke off is asked again, a refusal isn't", async () => {
  const again = stubService(claudeAnswer("schema_enforcement_failed", { type: "text", text: "{" }), claudeAnswer("end_turn", { type: "text", text: "{}" }));
  expect((await claude({ apiKey: "k" })(request())).text).toBe("{}");
  expect(again).toHaveLength(2);
  const refused = stubService(claudeAnswer("refusal"));
  await expect(claude({ apiKey: "k" })(request())).rejects.toThrow("declined");
  expect(refused).toHaveLength(1);
  stubService(Response.json({ type: "error", error: { type: "authentication_error", message: "no" } }, { status: 401 }));
  await expect(claude({ apiKey: "k" })(request())).rejects.toThrow("rejected this key");
});

const local = openai({ url: "http://localhost:11434/v1/", model: "qwen", apiKey: "" });
const chunk = (delta: object, finish: string | null = null) => ({ choices: [{ index: 0, delta, finish_reason: finish }] });

test("other services: text and tool calls that arrive in pieces", async () => {
  const sent = stubService([
    chunk({ role: "assistant", content: "Één " }),
    chunk({ content: "moment" }),
    chunk({ tool_calls: [{ index: 0, id: "a", function: { name: "read_cells", arguments: '{"cells":' } }] }),
    chunk({ tool_calls: [{ index: 0, function: { arguments: '"Sales!A1"}' } }, { index: 1, function: { name: "read_cells", arguments: '{"cel' } }] }),
    chunk({}, "tool_calls"),
    { choices: [], usage: {} },
  ]);
  const texts: string[] = [];
  const reply = await local(request({ onText: (text) => texts.push(text), tools: [{ name: "read_cells", description: "Reads.", schema: {} }] }));
  expect(texts).toEqual(["Één ", "Één moment"]);
  expect(reply.calls).toEqual([{ id: "a", name: "read_cells", input: { cells: "Sales!A1" } }, { id: "call_1_1", name: "read_cells", input: undefined }]);
  expect(sent[0]).toMatchObject({ url: "http://localhost:11434/v1/chat/completions", body: { model: "qwen", messages: [{ role: "system" }, { role: "user", content: "Hi" }] } });
  expect(sent[0]!.headers.has("authorization")).toBe(false);

  await local(request({ messages: [{ role: "assistant", reply }, { role: "user", results: [{ id: "a", content: "5", failed: false }, { id: "call_1_1", content: "no", failed: true }], text: "Go on" }] }));
  expect(sent[1]!.body.messages).toEqual([
    { role: "system", content: "Be brief." },
    { role: "assistant", content: "Één moment", tool_calls: [expect.objectContaining({ id: "a" }), { id: "call_1_1", type: "function", function: { name: "read_cells", arguments: "{}" } }] },
    { role: "tool", tool_call_id: "a", content: "5" },
    { role: "tool", tool_call_id: "call_1_1", content: "Error: no" },
    { role: "user", content: "Go on" },
  ]);
});

test("other services: reasoning and fields of their own go back with the answer", async () => {
  const signature = { google: { thought_signature: "abc" } };
  const sent = stubService([
    chunk({ reasoning_content: "Look ", reasoning_details: [{ type: "reasoning.text", text: "Look " }] }),
    chunk({ reasoning_content: "first.", reasoning_details: [{ type: "reasoning.encrypted", data: "x" }], reasoning: "Look first." }),
    chunk({ tool_calls: [{ index: 0, id: "a", type: "function", function: { name: "read_cells", arguments: "{" }, extra_content: signature }] }),
    chunk({ tool_calls: [{ index: 0, function: { arguments: "}" } }], extra_content: signature }, "tool_calls"),
  ]);
  const reply = await local(request());
  await local(request({ messages: [{ role: "assistant", reply }, { role: "user", results: [{ id: "a", content: "5", failed: false }] }] }));
  expect(sent[1]!.body.messages).toEqual([
    { role: "system", content: "Be brief." },
    {
      role: "assistant",
      content: null,
      reasoning_content: "Look first.",
      reasoning_details: [{ type: "reasoning.text", text: "Look " }, { type: "reasoning.encrypted", data: "x" }],
      extra_content: signature,
      tool_calls: [{ id: "a", type: "function", function: { name: "read_cells", arguments: "{}" }, extra_content: signature }],
    },
    { role: "tool", tool_call_id: "a", content: "5" },
  ]);
});

test("other services: every way to fail is said in words", async () => {
  const cases: [object[] | Response, string][] = [
    [[chunk({ content: "Half" })], "closed before the answer was finished"],
    [[chunk({ content: "Half" }, "length")], "too long"],
    [[{ error: { message: "out of memory" } }], "out of memory"],
    [[{ choices: "none" }], "can't read"],
    [new Response("no", { status: 401 }), "rejected the key"],
    [Response.json({ error: { message: "model not found" } }, { status: 404 }), "model not found"],
    [new Response("<html>", { status: 404 }), "doesn't have this address or the model qwen"],
  ];
  for (const [answer, message] of cases) {
    stubService(answer);
    await expect(local(request())).rejects.toThrow(message);
  }
  vi.stubGlobal("fetch", async () => Promise.reject(new TypeError("Failed to fetch")));
  await expect(local(request())).rejects.toThrow("Couldn't reach localhost:11434");
});

test("a table is read with someone's own model, without the app's server", async () => {
  class Reader {
    result = "";
    onload = () => {};
    readAsDataURL(file: Blob) {
      void file.arrayBuffer().then((data) => {
        this.result = `data:${file.type};base64,${Buffer.from(data).toString("base64")}`;
        this.onload();
      });
    }
  }
  const settings: ModelSettings = { use: "other", url: "https://api.example.com/v1", model: "m", apiKey: "mine" };
  const extraction = { tables: [{ name: "T", columns: [{ name: "A", kind: "text" }], rows: [{ cells: [{ value: "x", page: 1, quote: "x", uncertain: false }] }] }] };
  const sent = stubService([chunk({ content: JSON.stringify(extraction) }, "stop")], [chunk({ content: "Sorry" }, "stop")]);
  vi.stubGlobal("FileReader", Reader);
  const file = new Blob(["%PDF"], { type: "application/pdf" });
  const onRows = vi.fn();
  expect(await extractTables(settings, file, { instructions: "", signal, onRows })).toEqual(extraction);
  expect(onRows).toHaveBeenLastCalledWith(1);
  expect(sent[0]).toMatchObject({ url: "https://api.example.com/v1/chat/completions", body: { response_format: { type: "json_schema", json_schema: { strict: true, schema: { type: "object", additionalProperties: false, required: ["tables"] } } } } });
  expect(sent[0]!.headers.get("authorization")).toBe("Bearer mine");
  expect(JSON.stringify(sent[0]!.body.messages)).toContain(`data:application/pdf;base64,${btoa("%PDF")}`);
  await expect(extractTables(settings, file, { instructions: "", signal, onRows })).rejects.toThrow("usable table");
});

test("a service that can't hold a model to a schema is told in words", async () => {
  const settings: ModelSettings = { use: "other", url: "https://api.example.com/v1", model: "m", apiKey: "mine" };
  const unsupported = () => Response.json({ error: { message: "response_format is not supported" } }, { status: 400 });
  const extraction = { tables: [] };
  const png = new Blob(["x"], { type: "image/png" });
  vi.stubGlobal("FileReader", class { result = "data:image/png;base64,eA=="; onload = () => {}; readAsDataURL() { queueMicrotask(() => this.onload()); } });
  const sent = stubService(unsupported(), [chunk({ content: `Here it is:\n\`\`\`json\n${JSON.stringify(extraction)}\n\`\`\`` }, "stop")]);
  expect(await extractTables(settings, png, { instructions: "", signal, onRows: () => {} })).toEqual(extraction);
  expect(sent[1]!.body).not.toHaveProperty("response_format");
  expect(JSON.stringify(sent[1]!.body.messages)).toContain("fits this JSON Schema");
  // Any other reason to refuse comes back the second time, and is what the person reads.
  stubService(unsupported(), Response.json({ error: { message: "images are not supported" } }, { status: 400 }));
  await expect(extractTables(settings, png, { instructions: "", signal, onRows: () => {} })).rejects.toThrow("images are not supported");
});

test("the models of a service are offered when it lists them", async () => {
  const fetch = vi.fn(async (_url: unknown, _init?: RequestInit) => Response.json({ data: [{ id: "models/b" }, { id: "a" }] }));
  vi.stubGlobal("fetch", fetch);
  expect(await listModels("https://api.example.com/v1/", "mine", signal)).toEqual(["a", "b"]);
  expect(fetch.mock.calls[0]?.[0]).toBe("https://api.example.com/v1/models");
  vi.stubGlobal("fetch", async () => new Response("no", { status: 401 }));
  expect(await listModels("https://api.example.com/v1", "", signal)).toEqual([]);
  for (const { url } of SERVICES) expect(refuseSettings({ use: "other", url, model: "m", apiKey: "k" })).toBeNull();
});

const say = (text: string): Reply => ({ text, calls: [], raw: text });
const use = (...calls: [name: string, input: unknown][]): Reply => ({ text: "", calls: calls.map(([name, input], index) => ({ id: `${name}${index}`, name, input })), raw: calls });
/** A model that gives these replies in turn, and keeps the conversations it saw. */
function script(...replies: Reply[]) {
  const seen: Message[][] = [];
  const ask: AskModel = async ({ messages }) => {
    seen.push(messages);
    const reply = replies[seen.length - 1];
    if (!reply) throw new Error("The service is down.");
    return reply;
  };
  return { ask, seen };
}
const resultsOf = (messages: Message[]) => messages.flatMap((message) => ("results" in message ? (message.results ?? []) : [])).map(({ content, failed }) => [content, failed]);
const change = { title: "Raise", operations: [{ do: "write", at: "Sales!B2", rows: [[5]] }] };
const options = (ask: AskModel, tools: Partial<Tools> = {}) => ({ ask, signal, onText: () => {}, onAnswer: vi.fn(), tools: { read: () => "B2 5", change: async () => ({ text: "Applied.", ends: false }), ...tools } });

test("the loop reads, has a wrong change corrected, applies the next one and answers", async () => {
  const { ask, seen } = script(use(["read_cells", { cells: "Sales!B2" }]), use(["change_workbook", { title: "Raise", operations: [{ do: "dance" }] }], ["fly", {}]), use(["change_workbook", change]), say("Done."));
  const settings = options(ask);
  const done = await converse(NEW_CONVERSATION, "Raise it", settings);
  expect(resultsOf(done.messages)).toEqual([["B2 5", false], [expect.stringContaining("The input isn't valid. operations.0"), true], ["There is no tool called fly.", true], ["Applied.", false]]);
  expect(settings.onAnswer.mock.calls).toEqual([["Done."]]);
  // Services refuse a conversation in which something earlier was changed.
  seen.slice(1).forEach((messages, index) => expect(messages.slice(0, seen[index]!.length)).toEqual(seen[index]));
});

test("a no ends the turn, and the model hears it with the next question", async () => {
  const { ask, seen } = script(use(["change_workbook", change], ["read_cells", { cells: "Sales!B2" }]), say("Fine."));
  const cancelled = await converse(NEW_CONVERSATION, "Raise it", options(ask, { change: async () => ({ text: "The person decided against it.", ends: true }) }));
  expect(seen).toHaveLength(1);
  expect(cancelled.pending.map(({ content }) => content)).toEqual(["The person decided against it.", "Not done, because the person stopped before this."]);
  const next = await converse(cancelled, "Then leave it", options(ask));
  expect(seen[1]!.at(-1)).toEqual({ role: "user", results: cancelled.pending, text: "Then leave it" });
  expect(next.pending).toEqual([]);
});

test("a turn that breaks off can go on where it was", async () => {
  const { ask } = script(use(["read_cells", { cells: "Sales!B2" }]));
  const failure = await converse(NEW_CONVERSATION, "Look", options(ask)).catch((error: unknown) => error);
  if (!(failure instanceof TurnError)) throw new Error("It should have failed.");
  expect(failure.message).toBe("The service is down.");
  expect(failure.conversation.messages.map(({ role }) => role)).toEqual(["user", "assistant"]);
  expect(failure.conversation.pending).toMatchObject([{ content: "B2 5" }]);
  const endless: AskModel = async () => use(["read_cells", { cells: "Sales!B2" }]);
  await expect(converse(NEW_CONVERSATION, "Look", options(endless))).rejects.toThrow("too many steps");
  await expect(converse(NEW_CONVERSATION, "Look", { ...options(endless), signal: AbortSignal.abort() })).rejects.toBeInstanceOf(TurnError);
});

test("the model sees values, formulas and what stands in the way", () => {
  const file = runOperations(engine, blank, [
    { do: "add_sheet", name: "Q1 sales" },
    { do: "write", at: "'Q1 sales'!A1", rows: [["Item", "'007"], ["Share", 0.25], ["Double", "=B2*2"]] },
    { do: "format", cells: "'Q1 sales'!B2", number_format: "0%" },
    { do: "name_figure", name: "Share", cells: "'Q1 sales'!B2" },
  ], { job: null, by: "program" });
  const workbook = engine.Workbook.fromBytes(file);
  workbook.calculate();
  expect(readForModel(workbook, "'Q1 sales'!A1:ZZ9999")).toBe('A1 "Item"; B1 "007"\nA2 "Share"; B2 0.25 shown as 25%\nA3 "Double"; B3 =B2*2 is 0.5');
  expect(readForModel(workbook, "Sheet1!A1")).toBe("These cells are empty.");
  expect(() => readForModel(workbook, "Sales!A1")).toThrow("This workbook has: Sheet1, Q1 sales.");
  expect(() => readForModel(workbook, "A1")).toThrow("isn't a block of cells");
  expect(describeWorkbook(workbook, { job: null, selection: parseCells("'Q1 sales'!B2"), figures: readNamedFigures(workbook), failedChecks: [] })).toBe(
    "Sheets:\n- Sheet1: empty\n- 'Q1 sales': A1:B3\nSelected: 'Q1 sales'!B2\nFigures:\n- Share is 'Q1 sales'!B2",
  );
  workbook.free();
  const { changes } = previewOperations(engine, file, [{ do: "write", at: "'Q1 sales'!B2", rows: [[0.5]] }], { job: null, by: "program" });
  expect(describeChanges(changes)).toBe("Applied. These cells changed:\nQ1 sales!B2: 0.25 became 0.5\nQ1 sales!B3: 0.5 became 1");

  const started = engine.Workbook.fromBytes(applyEdit(engine, blank, budgetVsActual.create));
  started.calculate();
  const outline = describeWorkbook(started, { job: budgetVsActual, selection: null, figures: [], failedChecks: budgetVsActual.checks(started).filter(({ passed }) => !passed) });
  expect(outline).toContain("- compare: Compare actuals with budget");
  expect(outline).toMatch(/- comments: .*Not now: Compare the actuals/);
  started.free();
});

test("a key is kept only here, never sent over an open connection, and forgotten when asked", () => {
  const kept = new Map<string, string>();
  vi.stubGlobal("localStorage", { getItem: (key: string) => kept.get(key) ?? null, setItem: (key: string, value: string) => kept.set(key, value), removeItem: (key: string) => kept.delete(key) });
  expect(loadSettings()).toEqual({ use: "server" });
  const own: ModelSettings = { use: "claude", model: "claude-opus-5-6", apiKey: "mine" };
  expect(saveSettings(own)).toBe(true);
  expect(loadSettings()).toEqual(own);
  saveSettings({ use: "server" });
  expect(kept.size).toBe(0);
  kept.set("agentic-docs:model", "{broken");
  expect(loadSettings()).toEqual({ use: "server" });

  const other = (url: string, apiKey = "") => refuseSettings({ use: "other", url, model: "m", apiKey });
  expect(other("http://localhost:11434/v1", "k")).toBeNull();
  expect(other("http://192.168.1.5:11434/v1")).toBeNull();
  expect(other("http://192.168.1.5:11434/v1", "k")).toContain("isn't encrypted");
  expect(other("api.openai.com")).toContain("full base URL");
  expect(other("javascript:alert(1)")).toContain("full base URL");
  expect(refuseSettings({ ...own, apiKey: "" })).toContain("API key");
  expect([recipient({ use: "server" }, "api.mistral.ai"), recipient({ use: "server" }, undefined), recipient({ use: "server" }, null), recipient(own, null), recipient({ use: "other", url: "https://api.example.com/v1", model: "m", apiKey: "" }, "Anthropic")]).toEqual(["api.mistral.ai, through this app's server", "this app's server", null, "Anthropic", "api.example.com"]);
});
