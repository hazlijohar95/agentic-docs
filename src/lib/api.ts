import { ExtractEvent, type Extraction } from "../../shared/extraction.ts";

export async function extractTables(
  file: Blob,
  instructions: string,
  onRows: (rows: number) => void,
  signal: AbortSignal,
): Promise<Extraction> {
  const form = new FormData();
  form.set("file", file);
  form.set("instructions", instructions);
  const response = await fetch("/api/extract", { method: "POST", body: form, signal });
  if (!response.ok || !response.body) {
    const body: unknown = await response.json().catch(() => null);
    const message = body && typeof body === "object" && "message" in body ? String(body.message) : `The server returned ${response.status}.`;
    throw new Error(message);
  }

  const reader = response.body.pipeThrough(new TextDecoderStream()).getReader();
  let pending = "";
  while (true) {
    const { done, value } = await reader.read();
    if (done) break;
    pending += value;
    const lines = pending.split("\n");
    pending = lines.pop() ?? "";
    for (const line of lines) {
      const event = ExtractEvent.parse(JSON.parse(line));
      if (event.type === "progress") onRows(event.rows);
      if (event.type === "done") return event.extraction;
      if (event.type === "error") throw new Error(event.message);
    }
  }
  throw new Error("The connection closed before the extraction finished.");
}
