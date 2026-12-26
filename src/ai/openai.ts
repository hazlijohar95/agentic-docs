import { z } from "zod";
import { type AskModel, type Message, ModelError, type ModelRequest, TOO_LONG, type ToolCall } from "./model.ts";

interface Options {
  /** Up to and including the version: https://api.openai.com/v1 or http://localhost:11434/v1 */
  url: string;
  model: string;
  /** Models on someone's own computer need none. */
  apiKey: string;
  /** Whether the app's server asks, for everyone, instead of someone's browser. */
  isServer?: boolean;
}

/** Any service that speaks OpenAI's Chat Completions, which most providers and programs for local models do. */
export const openai = (options: Options): AskModel => async (request) => {
  const { messages, schema, onText } = request;
  const host = hostOf(options.url);
  let response = await send(options, request);
  // Not every service can hold a model to a schema. Then the model is only told what to write.
  if (schema && (response.status === 400 || response.status === 422)) {
    await response.body?.cancel();
    const system = `${request.system}\n\nAnswer with only a JSON object that fits this JSON Schema:\n${JSON.stringify(schema.schema)}`;
    response = await send(options, { ...request, system, schema: undefined });
  }
  if (!response.ok || !response.body) throw new ModelError(await describe(response, host, options));

  let text = "";
  let finish: string | null = null;
  const calls: { id: string; name: string; input: string; extra: object }[] = [];
  const reasoning: { reasoning_content?: string; reasoning_details?: unknown[]; extra_content?: unknown } = {};
  for await (const data of readEvents(response.body)) {
    const chunk = Chunk.safeParse(data);
    if (!chunk.success) throw new ModelError(`${host} sent an answer this app can't read.`);
    if (chunk.data.error) throw new ModelError(`${host} stopped with an error: ${chunk.data.error.message}`);
    const [choice] = chunk.data.choices ?? [];
    if (choice?.delta?.content) onText?.((text += choice.delta.content));
    const { reasoning_content, reasoning_details, extra_content } = choice?.delta ?? {};
    if (reasoning_content) reasoning.reasoning_content = (reasoning.reasoning_content ?? "") + reasoning_content;
    if (reasoning_details?.length) reasoning.reasoning_details = [...(reasoning.reasoning_details ?? []), ...reasoning_details];
    if (extra_content) reasoning.extra_content = extra_content;
    for (const { index, id, type: _, function: made, ...extra } of choice?.delta?.tool_calls ?? []) {
      const call = (calls[index ?? 0] ??= { id: "", name: "", input: "", extra: {} });
      call.id ||= id ?? "";
      call.name += made?.name ?? "";
      call.input += made?.arguments ?? "";
      Object.assign(call.extra, extra);
    }
    finish = choice?.finish_reason ?? finish;
  }
  if (finish === "length") throw new ModelError(TOO_LONG);
  if (finish === "content_filter") throw new ModelError(`${host} declined to answer this.`);
  if (finish === null) throw new ModelError(`The connection to ${host} closed before the answer was finished.`);

  // Some local programs leave out the id, and the answer to a call has to name one.
  const made = calls.filter(Boolean).map(({ id, name, input, extra }, index) => ({ id: id || `call_${messages.length}_${index}`, name, input, extra, parsed: parse(input) }));
  return {
    text,
    calls: made.map(({ id, name, parsed }): ToolCall => ({ id, name, input: parsed })),
    // Gemini, DeepSeek and others refuse to go on without the reasoning they sent along, or without a field of their own in
    // a call. Some services refuse a conversation with arguments that aren't JSON.
    raw: { role: "assistant", content: text || null, ...reasoning, ...(made.length && { tool_calls: made.map(({ id, name, input, extra, parsed }) => ({ ...extra, id, type: "function", function: { name, arguments: parsed === undefined || !input ? "{}" : input } })) }) },
  };
};

async function send({ url, model, apiKey, isServer }: Options, { system, messages, tools, schema, signal }: ModelRequest): Promise<Response> {
  try {
    return await fetch(`${trimmed(url)}/chat/completions`, {
      method: "POST",
      headers: { "Content-Type": "application/json", ...bearer(apiKey) },
      body: JSON.stringify({
        model,
        stream: true,
        messages: [{ role: "system", content: system }, ...messages.flatMap(toOpenAI)],
        ...(tools && { tools: tools.map(({ name, description, schema }) => ({ type: "function", function: { name, description, parameters: schema } })) }),
        ...(schema && { response_format: { type: "json_schema", json_schema: { name: schema.name, strict: true, schema: schema.schema } } }),
      }),
      signal,
    });
  } catch (error) {
    if (signal.aborted) throw error;
    throw new ModelError(`Couldn't reach ${hostOf(url)}. ${isServer ? "Check AI_BASE_URL on the server." : "Check the address, and that it accepts requests from this page (CORS)."}`, { cause: error });
  }
}

const trimmed = (url: string) => url.replace(/\/+$/, "");
const bearer = (apiKey: string) => (apiKey ? { Authorization: `Bearer ${apiKey}` } : undefined);

const Models = z.object({ data: z.array(z.object({ id: z.string() })) });

/** The names of a service's models, or none when it doesn't tell. */
export async function listModels(url: string, apiKey: string, signal: AbortSignal): Promise<string[]> {
  try {
    const response = await fetch(`${trimmed(url)}/models`, { headers: bearer(apiKey), signal });
    // Gemini puts this in front of its names and takes them without it.
    return Models.parse(await response.json()).data.map(({ id }) => id.replace(/^models\//, "")).sort();
  } catch {
    return [];
  }
}

const Chunk = z.object({
  error: z.object({ message: z.string() }).nullish(),
  choices: z
    .array(
      z.object({
        finish_reason: z.string().nullish(),
        delta: z
          .object({
            content: z.string().nullish(),
            reasoning_content: z.string().nullish(),
            reasoning_details: z.array(z.unknown()).nullish(),
            extra_content: z.unknown().optional(),
            tool_calls: z.array(z.looseObject({ index: z.number().nullish(), id: z.string().nullish(), type: z.string().nullish(), function: z.object({ name: z.string().nullish(), arguments: z.string().nullish() }).nullish() })).nullish(),
          })
          .nullish(),
      }),
    )
    .nullish(),
});

function toOpenAI(message: Message): object[] {
  if (message.role === "assistant") return [z.record(z.string(), z.unknown()).parse(message.reply.raw)];
  const results = (message.results ?? []).map(({ id, content, failed }) => ({ role: "tool", tool_call_id: id, content: failed ? `Error: ${content}` : content }));
  if ("file" in message) {
    const { data, mediaType } = message.file;
    const url = `data:${mediaType};base64,${data}`;
    const file = mediaType === "application/pdf" ? { type: "file", file: { filename: "document.pdf", file_data: url } } : { type: "image_url", image_url: { url } };
    return [{ role: "user", content: [file, { type: "text", text: message.text }] }];
  }
  return message.text ? [...results, { role: "user", content: message.text }] : results;
}

async function* readEvents(body: ReadableStream<Uint8Array<ArrayBuffer>>): AsyncGenerator<unknown> {
  for await (const line of readLines(body)) {
    const data = /^data:\s*(.*)$/.exec(line)?.[1]?.trim();
    if (data === "[DONE]") return;
    if (data) yield parse(data);
  }
}

/** The lines of a response as they arrive. */
export async function* readLines(body: ReadableStream<Uint8Array<ArrayBuffer>>): AsyncGenerator<string> {
  const reader = body.pipeThrough(new TextDecoderStream()).getReader();
  let pending = "";
  try {
    while (true) {
      const { done, value } = await reader.read();
      const lines = (pending + (value ?? "")).split(/\r?\n/);
      pending = done ? "" : (lines.pop() ?? "");
      yield* lines.filter(Boolean);
      if (done) return;
    }
  } finally {
    // Also when the caller stops early, so that the service stops writing.
    void reader.cancel().catch(() => {});
  }
}

/** Undefined for text that isn't JSON, which then fails the check of whatever reads it. */
function parse(json: string): unknown {
  try {
    return JSON.parse(json || "{}");
  } catch {
    return undefined;
  }
}

export function hostOf(url: string): string {
  return URL.canParse(url) ? new URL(url).host : url;
}

async function describe(response: Response, host: string, { model, isServer }: Options): Promise<string> {
  const { status } = response;
  if (status === 401 || status === 403) return `${host} rejected the key. ${isServer ? "Check AI_API_KEY on the server." : "Check it under Change model."}`;
  if (status === 429) return `The rate limit of ${host} was reached, or its credit is used up. Try again later.`;
  const body = z.object({ error: z.union([z.string(), z.object({ message: z.string() }).transform(({ message }) => message)]) }).safeParse(await response.json().catch(() => null));
  if (body.success) return `${host} returned an error (${status}): ${body.data.error}`;
  return status === 404 ? `${host} doesn't have this address or the model ${model}.` : `${host} returned an error (${status}).`;
}
