import { serve } from "@hono/node-server";
import { serveStatic } from "@hono/node-server/serve-static";
import { createApp } from "./app.ts";
import { readKey } from "./key.ts";

const port = Number(process.env.PORT || 5180);
const hostname = process.env.HOST || "127.0.0.1";

function start() {
  const key = readKey();
  if (!key && !["127.0.0.1", "::1", "localhost"].includes(hostname)) {
    throw new Error(`Without an access key this server only listens on 127.0.0.1, not on ${hostname}. Set AGENTIC_DOCS_API_KEY; \`openssl rand -hex 32\` makes one.`);
  }
  const app = createApp({ key });
  app.use("*", serveStatic({ root: "./dist" }));
  serve({ fetch: app.fetch, hostname, port }, () => {
    console.log(`Agentic Docs is on http://${hostname}:${port}. The API is ${key ? "on" : "off, because AGENTIC_DOCS_API_KEY is not set"}.`);
  });
}

try {
  start();
} catch (error) {
  console.error(error instanceof Error ? error.message : error);
  process.exitCode = 1;
}
