import { serve } from "@hono/node-server";
import { serveStatic } from "@hono/node-server/serve-static";
import { createApp } from "./app.ts";

const app = createApp();
app.use("*", serveStatic({ root: "./dist" }));

const port = Number(process.env.PORT ?? 5180);
serve({ fetch: app.fetch, hostname: "127.0.0.1", port }, () => {
  console.log(`http://127.0.0.1:${port}`);
});
