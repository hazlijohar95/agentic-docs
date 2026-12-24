import { afterEach, beforeEach, expect, test, vi } from "vitest";
import type { Extraction } from "../shared/extraction.ts";
import { createApp } from "../server/app.ts";
import { type Extract, extractWithClaude, ExtractError } from "../server/extract.ts";

const EXTRACTION: Extraction = {
  tables: [
    {
      name: "Lines",
      columns: [{ name: "Item", kind: "text" }],
      rows: [{ cells: [{ value: "Paper", page: 1, quote: "Paper", uncertain: false }] }],
    },
  ],
};

function post(extract: Extract, file = new File(["%PDF"], "a.pdf", { type: "application/pdf" }), headers = {}) {
  const body = new FormData();
  body.set("file", file);
  body.set("instructions", " line items ");
  return createApp({ extract }).request("http://localhost/api/extract", {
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
    expect(request).toMatchObject({ mediaType: "application/pdf", instructions: "line items", data: btoa("%PDF") });
    request.onRows(1);
    return EXTRACTION;
  });
  expect(await readEvents(response)).toEqual([
    { type: "progress", rows: 0 },
    { type: "progress", rows: 1 },
    { type: "done", extraction: EXTRACTION },
  ]);
});

test("reports a failed extraction", async () => {
  const response = await post(async () => {
    throw new ExtractError("Too long.");
  });
  expect((await readEvents(response)).at(-1)).toEqual({ type: "error", message: "Too long." });
});

test("rejects other websites and other file types", async () => {
  const extract = vi.fn<Extract>();
  expect((await post(extract, undefined, { Origin: "https://evil.example" })).status).toBe(403);
  expect((await post(extract, new File(["x"], "a.txt", { type: "text/plain" }))).status).toBe(415);
  expect(extract).not.toHaveBeenCalled();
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

const request = { data: "AAAA", mediaType: "application/pdf", instructions: "", signal: new AbortController().signal, onRows: () => {} } as const;

test("reads the last answer Claude streams and sends the file as a document", async () => {
  const fetch = stubClaude(['{"tables":', JSON.stringify(EXTRACTION)], "end_turn");
  expect(await extractWithClaude(request)).toEqual(EXTRACTION);
  const body: unknown = JSON.parse(String(fetch.mock.calls[0]?.[1]?.body));
  expect(body).toMatchObject({
    model: "claude-opus-5-6",
    output_config: { format: { type: "json_schema" } },
    messages: [{ content: [{ type: "document", source: { media_type: "application/pdf", data: "AAAA" } }, { type: "text" }] }],
  });
});

test.each([
  ["max_tokens", /more rows than fit/],
  ["refusal", /declined/],
  ["schema_enforcement_failed", /Try again/],
])("never returns a table when Claude stops with %s", async (stopReason, message) => {
  stubClaude([JSON.stringify(EXTRACTION)], stopReason);
  await expect(extractWithClaude(request)).rejects.toThrow(message);
});
