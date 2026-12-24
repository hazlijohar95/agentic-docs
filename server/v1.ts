import { type Context, Hono } from "hono";
import { bodyLimit } from "hono/body-limit";
import { timingSafeEqual } from "hono/utils/buffer";
import type { LinkedChange, OutputFormat } from "../src/office/refresh.ts";
import { OfficeError } from "./office-error.ts";
import type { OfficeResult, OfficeTask } from "./office.ts";
import type { Run } from "./runner.ts";

const MOST_FILE_BYTES = 20 * 1024 * 1024;
const FORM_OVERHEAD_BYTES = 64 * 1024;

const TYPES: Record<OutputFormat, string> = {
  docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
};

/** The API for other programs: create, compare and update. Every answer is JSON, so warnings always come with the file. */
export function createV1(key: string | null, run: Run) {
  const v1 = new Hono();

  v1.use("*", async (c, next) => {
    c.header("Cache-Control", "no-store");
    await next();
  });
  v1.use("*", async (c, next) => {
    if (key === null) throw new OfficeError("access_not_configured", "This server has no access key, so the API is off. Set AGENTIC_DOCS_API_KEY and restart it.");
    const [, sent] = /^Bearer +(\S+)$/i.exec(c.req.header("Authorization") ?? "") ?? [];
    if (!sent || !(await timingSafeEqual(sent, key))) {
      c.header("WWW-Authenticate", "Bearer");
      throw new OfficeError("unauthorized", "Send the access key as `Authorization: Bearer <key>`.");
    }
    await next();
  });
  v1.use(
    "*",
    bodyLimit({
      maxSize: 2 * MOST_FILE_BYTES + FORM_OVERHEAD_BYTES,
      onError: () => {
        throw new OfficeError("too_large", "The request is larger than two files of 20 MB.");
      },
    }),
  );

  v1.post("/create", async (c) => {
    const form = await readForm(c);
    const format = form.get("format");
    if (format !== "docx" && format !== "pptx") throw new OfficeError("invalid_request", "Set `format` to docx for a memo or pptx for slides.");
    const { file, linked, warnings } = await run({ action: "create", format, workbook: (await readFile(form, "workbook")).bytes });
    return c.json({ file: fileJson(file), linked, warnings });
  });

  v1.post("/compare", async (c) => {
    const { linked, changes, warnings } = await run(await readPair(c, "compare"));
    return c.json({ linked, differences: changes.map(changeJson), warnings });
  });

  v1.post("/update", async (c) => {
    const { file, linked, changes, warnings } = await run(await readPair(c, "update"));
    const [updated, kept] = [changes.filter(({ status }) => status === "outdated"), changes.filter(({ status }) => status !== "outdated")];
    return c.json({ file: fileJson(file), linked, updated: updated.map(changeJson), kept: kept.map(changeJson), warnings });
  });

  v1.all("*", () => {
    throw new OfficeError("not_found", "The API has POST /v1/create, /v1/compare and /v1/update.");
  });

  v1.onError((error, c) => {
    if (error instanceof OfficeError) {
      if (error.code === "busy") c.header("Retry-After", "30");
      return c.json({ code: error.code, message: error.message }, error.status);
    }
    // Only where it went wrong, never the content of a file.
    console.error(`${c.req.method} ${c.req.path} failed: ${error.message}`);
    return c.json({ code: "internal", message: "Something went wrong on the server. Its log says where." }, 500);
  });

  return v1;
}

async function readForm(c: Context): Promise<FormData> {
  try {
    return await c.req.formData();
  } catch {
    throw new OfficeError("invalid_request", "Send the files as multipart/form-data.");
  }
}

async function readFile(form: FormData, field: string): Promise<{ name: string; bytes: Uint8Array }> {
  const file = form.get(field);
  if (!(file instanceof File) || !file.size) throw new OfficeError("invalid_request", `Send a file in the field \`${field}\`.`);
  if (file.size > MOST_FILE_BYTES) throw new OfficeError("too_large", `The ${field} is larger than 20 MB.`);
  return { name: file.name, bytes: new Uint8Array(await file.arrayBuffer()) };
}

async function readPair(c: Context, action: "compare" | "update"): Promise<OfficeTask> {
  const form = await readForm(c);
  const workbook = await readFile(form, "workbook");
  const { name, bytes } = await readFile(form, "file");
  return { action, workbook: workbook.bytes, file: bytes, name };
}

function fileJson(file: OfficeResult["file"]) {
  if (!file) throw new Error("There is no file to return.");
  return { name: file.name, type: TYPES[file.format], data: Buffer.from(file.bytes).toString("base64") };
}

/** What Word shows for a figure that was typed over can't be told apart from the text around it, so it has no old value. */
const changeJson = ({ status, key, label, before, after }: LinkedChange) => ({ status, key, label, old: before === "" ? null : before, new: after });
