import { Hono } from "hono";
import { bodyLimit } from "hono/body-limit";
import { csrf } from "hono/csrf";
import { stream } from "hono/streaming";
import { type ExtractEvent, isMediaType, MAX_FILE_BYTES } from "../shared/extraction.ts";
import { describeError, type Extract, extractWithClaude } from "./extract.ts";

const FORM_OVERHEAD_BYTES = 64 * 1024;

export function createApp(extract: Extract = extractWithClaude) {
  const app = new Hono();

  // Each request spends API credit, so other websites must not be able to post here.
  app.use("/api/*", csrf());

  app.post(
    "/api/extract",
    bodyLimit({
      maxSize: MAX_FILE_BYTES + FORM_OVERHEAD_BYTES,
      onError: (c) => c.json({ message: "The file is larger than 20 MB." }, 413),
    }),
    async (c) => {
      const form = await c.req.formData();
      const file = form.get("file");
      const instructions = form.get("instructions");
      if (!(file instanceof File) || !isMediaType(file.type)) {
        return c.json({ message: "Send a PDF, PNG, JPEG, WebP or GIF file." }, 415);
      }
      const mediaType = file.type;
      const data = Buffer.from(await file.arrayBuffer()).toString("base64");

      c.header("Content-Type", "application/x-ndjson");
      return stream(c, async (output) => {
        const abort = new AbortController();
        output.onAbort(() => abort.abort());
        const send = (event: ExtractEvent) => output.write(`${JSON.stringify(event)}\n`);

        let rows = 0;
        await send({ type: "progress", rows });
        try {
          const extraction = await extract({
            data,
            mediaType,
            instructions: typeof instructions === "string" ? instructions.trim().slice(0, 2000) : "",
            signal: abort.signal,
            onRows: (count) => {
              if (count === rows) return;
              rows = count;
              void send({ type: "progress", rows });
            },
          });
          await send({ type: "done", extraction });
        } catch (error) {
          if (abort.signal.aborted) return;
          console.error(error);
          await send({ type: "error", message: describeError(error) });
        }
      });
    },
  );

  return app;
}
