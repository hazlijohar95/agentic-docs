import { ExtractEvent, type Extraction, isMediaType } from "../../shared/extraction.ts";
import { extract, type ExtractRequest } from "./extract.ts";
import { type AskModel, ModelError, type Reply, ReplyEvent } from "./model.ts";
import { openai, readLines } from "./openai.ts";
import type { ModelSettings } from "./settings.ts";

/** The model for the assistant. With someone's own key the browser asks the service itself, so the key never reaches the app's server. */
export const connect = (settings: ModelSettings): AskModel => (settings.use === "server" ? askServer : direct(settings));

// Anthropic's SDK is large, so only its users load it.
const direct = (settings: Exclude<ModelSettings, { use: "server" }>): AskModel =>
  settings.use === "claude" ? async (request) => (await import("./claude.ts")).claude(settings)(request) : openai(settings);

/** The server adds the instructions and the tools itself, so that it can't be used for anything else. */
const askServer: AskModel = async ({ messages, signal, onText }) => {
  let text = "";
  const response = await post("/api/assistant", { body: JSON.stringify({ messages }), headers: { "Content-Type": "application/json" }, signal });
  for await (const line of readLines(response)) {
    const event = ReplyEvent.parse(JSON.parse(line));
    if (event.type === "text") onText?.((text += event.text));
    if (event.type === "done") return event.reply satisfies Reply;
    if (event.type === "error") throw new ModelError(event.message);
  }
  throw new ModelError("The connection closed before the answer was finished.");
};

export async function extractTables(settings: ModelSettings, file: Blob, { instructions, signal, onRows }: Omit<ExtractRequest, "file">): Promise<Extraction> {
  if (settings.use !== "server") {
    if (!isMediaType(file.type)) throw new ModelError("Only a PDF, PNG, JPEG, WebP or GIF file can be read.");
    return extract(direct(settings), { file: { data: await toBase64(file), mediaType: file.type }, instructions, signal, onRows });
  }
  const form = new FormData();
  form.set("file", file);
  form.set("instructions", instructions);
  for await (const line of readLines(await post("/api/extract", { body: form, signal }))) {
    const event = ExtractEvent.parse(JSON.parse(line));
    if (event.type === "progress") onRows(event.rows);
    if (event.type === "done") return event.extraction;
    if (event.type === "error") throw new ModelError(event.message);
  }
  throw new ModelError("The connection closed before the extraction finished.");
}

async function post(path: string, init: RequestInit): Promise<ReadableStream<Uint8Array<ArrayBuffer>>> {
  const response = await fetch(path, { method: "POST", ...init }).catch((error: unknown) => {
    if (init.signal?.aborted) throw error;
    throw new ModelError("Couldn't reach the app's server. Check that it is running.", { cause: error });
  });
  if (response.ok && response.body) return response.body;
  const body: unknown = await response.json().catch(() => null);
  throw new ModelError(body && typeof body === "object" && "message" in body ? String(body.message) : `The server returned ${response.status}.`);
}

const toBase64 = (file: Blob) =>
  new Promise<string>((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result).replace(/^[^,]*,/, ""));
    reader.onerror = () => reject(new ModelError("The file could not be read."));
    reader.readAsDataURL(file);
  });
