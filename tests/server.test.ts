import { readFileSync } from "node:fs";
import { afterEach, beforeEach, expect, test, vi } from "vitest";
import { ServerInfo } from "../shared/account.ts";
import type { Extraction } from "../shared/extraction.ts";
import { createApp } from "../server/app.ts";
import { readModel } from "../server/model.ts";
import { claude } from "../src/ai/claude.ts";
import { extract } from "../src/ai/extract.ts";
import { type AskModel, ModelError, type Reply } from "../src/ai/model.ts";
import { recipient } from "../src/ai/settings.ts";

const EXTRACTION: Extraction = {
  tables: [
    {
      name: "Lines",
      columns: [{ name: "Item", kind: "text" }],
      rows: [{ cells: [{ value: "Paper", page: 1, quote: "Paper", uncertain: false }] }],
    },
  ],
};

const reply = (text: string): Reply => ({ text, calls: [], raw: null });

function post(ask: AskModel, file = new File(["%PDF"], "a.pdf", { type: "application/pdf" }), headers = {}) {
  const body = new FormData();
  body.set("file", file);
  body.set("instructions", " line items ");
  return createApp({ model: { ask, recipient: "Test" } }).request("http://localhost/api/extract", {
    method: "POST",
    body,
    headers: { Origin: "http://localhost", ...headers },
  });
}

const readEvents = async (response: Response): Promise<unknown[]> =>
  (await response.text()).trim().split("\n").map((line): unknown => JSON.parse(line));

beforeEach(() => {
  vi.spyOn(console, "error").mockImplementation(() => {});
});
afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
  vi.unstubAllEnvs();
});

test("streams progress, then the extraction", async () => {
  const response = await post(async (request) => {
    expect(request.messages).toEqual([{ role: "user", file: { mediaType: "application/pdf", data: btoa("%PDF") }, text: "Extract the tables. Instructions: line items" }]);
    request.onText?.('{"tables":[{"rows":[{"cells"');
    return reply(JSON.stringify(EXTRACTION));
  });
  expect(await readEvents(response)).toEqual([
    { type: "progress", rows: 0 },
    { type: "progress", rows: 1 },
    { type: "done", extraction: EXTRACTION },
  ]);
});

test("reports a failed extraction", async () => {
  const response = await post(async () => {
    throw new ModelError("Too long.");
  });
  expect((await readEvents(response)).at(-1)).toEqual({ type: "error", message: "Too long." });
});

test("rejects other websites and other file types", async () => {
  const ask = vi.fn<AskModel>();
  expect((await post(ask, undefined, { Origin: "https://evil.example" })).status).toBe(403);
  expect((await post(ask, new File(["x"], "a.txt", { type: "text/plain" }))).status).toBe(415);
  expect(ask).not.toHaveBeenCalled();
});

/** Answers the SDK's request the way the Messages API streams it. */
function stubClaude(texts: string[], stopReason: string) {
  const events = [
    { type: "message_start", message: { id: "m", type: "message", role: "assistant", model: "x", content: [], stop_reason: null, usage: { input_tokens: 1, output_tokens: 1 } } },
    ...texts.flatMap((text, index) => [
      { type: "content_block_start", index, content_block: { type: "text", text: "" } },
      { type: "content_block_delta", index, delta: { type: "text_delta", text } },
      { type: "content_block_stop", index },
    ]),
    { type: "message_delta", delta: { stop_reason: stopReason }, usage: { output_tokens: 1 } },
    { type: "message_stop" },
  ];
  const body = events.map((event) => `event: ${event.type}\ndata: ${JSON.stringify(event)}\n\n`).join("");
  const fetch = vi.fn(async (_url: unknown, _init?: RequestInit) => new Response(body, { headers: { "content-type": "text/event-stream" } }));
  vi.stubGlobal("fetch", fetch);
  vi.stubEnv("ANTHROPIC_API_KEY", "test");
  return fetch;
}

const request = { file: { data: "AAAA", mediaType: "application/pdf" }, instructions: "", signal: new AbortController().signal, onRows: () => {} } as const;

test("the assistant gets the server's own instructions and streams only what was added", async () => {
  const send = (ask: AskModel, body: unknown, origin = "http://localhost", type = "application/json") =>
    createApp({ model: { ask, recipient: "Test" } }).request("http://localhost/api/assistant", { method: "POST", body: JSON.stringify(body), headers: { Origin: origin, "Content-Type": type } });
  const messages = [{ role: "user", text: "Hello" }];
  const response = await send(async ({ system, tools, messages: sent, onText }) => {
    expect(system).toContain("Excel workbook");
    expect(tools?.map(({ name }) => name)).toEqual(["read_cells", "change_workbook"]);
    expect(sent).toEqual(messages);
    onText?.("Good");
    onText?.("Good day");
    return reply("Good day");
  }, { messages, system: "Something else" });
  expect(await readEvents(response)).toEqual([{ type: "text", text: "Good" }, { type: "text", text: " day" }, { type: "done", reply: reply("Good day") }]);

  const ask = vi.fn<AskModel>(async () => Promise.reject(new TypeError("secret detail")));
  expect((await send(ask, { messages: [] })).status).toBe(400);
  // A page elsewhere can only send types like this without the browser asking this server first.
  expect((await send(ask, { messages }, "https://evil.example", "text/plain")).status).toBe(403);
  expect((await send(ask, { messages: [{ role: "user", text: "x".repeat(5 * 1024 * 1024) }] })).status).toBe(413);
  expect(ask).not.toHaveBeenCalled();
  expect(await readEvents(await send(ask, { messages }))).toEqual([{ type: "error", message: "Something went wrong. See the server log." }]);
});

test("the server can use any service, and says which", async () => {
  expect(readModel({}).recipient).toBe("Anthropic");
  // Docker Compose passes settings that aren't there as empty text.
  expect(readModel({ AI_BASE_URL: "", AI_MODEL: " ", AI_API_KEY: "" }).recipient).toBe("Anthropic");
  for (const half of [{ AI_BASE_URL: "https://api.example.com/v1" }, { AI_MODEL: "m" }, { AI_API_KEY: "k" }, { AI_BASE_URL: "api.example.com", AI_MODEL: "m" }]) expect(() => readModel(half)).toThrow("needed together");

  const model = readModel({ AI_BASE_URL: "http://models.internal:4000/v1", AI_MODEL: "m", AI_API_KEY: "ours" });
  const app = createApp({ model });
  expect(await (await app.request("/api/server")).json()).toEqual({ recipient: "models.internal:4000", accounts: false, user: null });
  const fetch = vi.fn(async (_url: unknown, _init?: RequestInit) => new Response("no", { status: 401 }));
  vi.stubGlobal("fetch", fetch);
  const answer = await app.request("http://localhost/api/assistant", { method: "POST", body: JSON.stringify({ messages: [{ role: "user", text: "Hi" }] }), headers: { Origin: "http://localhost", "Content-Type": "application/json" } });
  expect(await readEvents(answer)).toEqual([{ type: "error", message: "models.internal:4000 rejected the key. Check AI_API_KEY on the server." }]);
  expect(fetch.mock.calls[0]?.[0]).toBe("http://models.internal:4000/v1/chat/completions");
  expect(new Headers(fetch.mock.calls[0]?.[1]?.headers).get("authorization")).toBe("Bearer ours");
});

test("reads the last answer Claude streams and sends the file as a document", async () => {
  const fetch = stubClaude(['{"tables":', JSON.stringify(EXTRACTION)], "end_turn");
  expect(await extract(claude(), request)).toEqual(EXTRACTION);
  const body: unknown = JSON.parse(String(fetch.mock.calls[0]?.[1]?.body));
  expect(body).toMatchObject({
    model: "claude-opus-5-6",
    output_config: { format: { type: "json_schema" } },
    messages: [{ content: [{ type: "document", source: { media_type: "application/pdf", data: "AAAA" } }, { type: "text" }] }],
  });
});

test.each([
  ["max_tokens", /too long/],
  ["refusal", /declined/],
  ["schema_enforcement_failed", /Try again/],
])("never returns a table when Claude stops with %s", async (stopReason, message) => {
  stubClaude([JSON.stringify(EXTRACTION)], stopReason);
  await expect(extract(claude(), request)).rejects.toThrow(message);
});

test("the app without a server says so in a form the app reads", () => {
  const info = ServerInfo.parse(JSON.parse(readFileSync("web/public/api/server", "utf8")));
  expect(info).toEqual({ recipient: null, accounts: false, user: null });
  expect(recipient({ use: "server" }, info.recipient)).toBeNull();
});
