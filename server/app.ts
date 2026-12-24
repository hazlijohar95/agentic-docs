import { Hono } from "hono";
import { basicAuth } from "hono/basic-auth";
import { bodyLimit } from "hono/body-limit";
import { csrf } from "hono/csrf";
import { stream } from "hono/streaming";
import { timingSafeEqual } from "hono/utils/buffer";
import { type ExtractEvent, isMediaType, MAX_FILE_BYTES } from "../shared/extraction.ts";
import { describeError, type Extract, extractWithClaude } from "./extract.ts";
import type { OfficeResult, OfficeTask } from "./office.ts";
import { createRunner, OFFICE_WORKER, type Run } from "./runner.ts";
import { createV1 } from "./v1.ts";

const FORM_OVERHEAD_BYTES = 64 * 1024;

interface Options {
  /** The access key. Without one the API is off, and the app is open to whoever can reach the server. */
  key?: string | null;
  extract?: Extract;
  run?: Run<OfficeTask, OfficeResult>;
}

export function createApp({ key = null, extract = extractWithClaude, run = createRunner(OFFICE_WORKER) }: Options = {}) {
  const app = new Hono();

  app.get("/health", (c) => c.json({ ok: true }));
  // Before the password below, because programs send the key in their own way.
  app.route("/v1", createV1(key, run));

  // A browser asks for a password by itself and sends it along from then on. Any user name will do.
  if (key !== null) app.use("*", basicAuth({ realm: "Agentic Docs", verifyUser: (_name, password) => timingSafeEqual(password, key) }));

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
