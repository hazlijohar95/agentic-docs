import { type Context, Hono } from "hono";
import { basicAuth } from "hono/basic-auth";
import { bodyLimit } from "hono/body-limit";
import { csrf } from "hono/csrf";
import { stream } from "hono/streaming";
import { timingSafeEqual } from "hono/utils/buffer";
import { z } from "zod";
import type { ServerInfo } from "../shared/account.ts";
import { type ExtractEvent, isMediaType, MAX_FILE_BYTES } from "../shared/extraction.ts";
import { SYSTEM, TOOLS } from "../src/ai/assistant.ts";
import { extract } from "../src/ai/extract.ts";
import { Message, ModelError, type ReplyEvent } from "../src/ai/model.ts";
import { createAccountRoutes, identify, limitAi, type WithUser } from "./account-routes.ts";
import type { Accounts } from "./accounts.ts";
import { readModel, type ServerModel } from "./model.ts";
import type { OfficeResult, OfficeTask } from "./office.ts";
import { createRunner, OFFICE_WORKER, type Run, WORKBOOK_WORKER } from "./runner.ts";
import { createV1 } from "./v1.ts";
import type { WorkbookResult, WorkbookTask } from "./workbook.ts";

const FORM_OVERHEAD_BYTES = 64 * 1024;
const MAX_CONVERSATION_BYTES = 4 * 1024 * 1024;
const Conversation = z.object({ messages: z.array(Message).min(1) });

interface Options {
  /** The access key. Without one the API is off, and without accounts too the app is open to whoever can reach the server. */
  key?: string | null;
  /** With accounts, anyone can open the app, and people sign in to sync their files and to use the server's AI. */
  accounts?: Accounts | null;
  model?: ServerModel;
  run?: Run<OfficeTask, OfficeResult>;
  runWorkbook?: Run<WorkbookTask, WorkbookResult>;
}

export function createApp({ key = null, accounts = null, model: { ask, recipient } = readModel(), run = createRunner(OFFICE_WORKER), runWorkbook = createRunner(WORKBOOK_WORKER) }: Options = {}) {
  const app = new Hono<WithUser>();

  app.get("/health", (c) => c.json({ ok: true }));
  // Before the password below, because programs send the key in their own way.
  app.route("/v1", createV1(key, run, runWorkbook));

  // A browser asks for a password by itself and sends it along from then on. Any user name will do.
  if (key !== null && !accounts) app.use("*", basicAuth({ realm: "Agentic Docs", verifyUser: (_name, password) => timingSafeEqual(password, key) }));

  // Requests spend API credit and change files, so other websites must not be able to send them.
  app.use("/api/*", csrf());
  if (accounts) {
    for (const path of ["/api/server", "/api/extract", "/api/assistant"]) app.use(path, identify(accounts));
    for (const path of ["/api/extract", "/api/assistant"]) app.use(path, limitAi(accounts));
    app.route("/api", createAccountRoutes(accounts));
  }

  app.get("/api/server", (c) => c.json({ recipient, accounts: !!accounts, user: c.get("user") ?? null } satisfies ServerInfo));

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
      const { type: mediaType } = file;
      const data = Buffer.from(await file.arrayBuffer()).toString("base64");
      return answer<ExtractEvent>(c, async (send, signal) => {
        let rows = 0;
        send({ type: "progress", rows });
        const extraction = await extract(ask, {
          file: { data, mediaType },
          instructions: typeof instructions === "string" ? instructions.trim().slice(0, 2000) : "",
          signal,
          onRows: (count) => {
            if (count === rows) return;
            rows = count;
            send({ type: "progress", rows });
          },
        });
        send({ type: "done", extraction });
      });
    },
  );

  app.post(
    "/api/assistant",
    bodyLimit({ maxSize: MAX_CONVERSATION_BYTES, onError: (c) => c.json({ message: "This conversation is too long. Start a new one." }, 413) }),
    async (c) => {
      const request = Conversation.safeParse(await c.req.json().catch(() => null));
      if (!request.success) return c.json({ message: "The conversation isn't valid. Start a new one." }, 400);
      return answer<ReplyEvent>(c, async (send, signal) => {
        let sent = 0;
        const onText = (text: string) => {
          if (text.length <= sent) return;
          send({ type: "text", text: text.slice(sent) });
          sent = text.length;
        };
        send({ type: "done", reply: await ask({ system: SYSTEM, tools: TOOLS, messages: request.data.messages, signal, onText }) });
      });
    },
  );

  return app;
}

/** Streams events as lines of JSON. The last one is an error when the work fails. */
function answer<Event>(c: Context, work: (send: (event: Event | { type: "error"; message: string }) => void, signal: AbortSignal) => Promise<void>) {
  c.header("Content-Type", "application/x-ndjson");
  return stream(c, async (output) => {
    const abort = new AbortController();
    output.onAbort(() => abort.abort());
    // Writes keep their order, and the stream closes only after the last one.
    let written: Promise<unknown> = Promise.resolve();
    const send = (event: Event | { type: "error"; message: string }) => {
      written = written.then(() => output.write(`${JSON.stringify(event)}\n`));
    };
    try {
      await work(send, abort.signal);
    } catch (error) {
      if (abort.signal.aborted) return;
      console.error(error);
      send({ type: "error", message: error instanceof ModelError ? error.message : "Something went wrong. See the server log." });
    }
    await written;
  });
}
