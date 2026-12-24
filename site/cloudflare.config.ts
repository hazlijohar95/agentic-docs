import { bindings, defineConfig } from "cf/config";
import * as entrypoint from "./worker/index.ts" with { type: "cf-worker" };

export default defineConfig({
  worker: {
    name: "agentic-docs-site",
    entrypoint,
    // Keep in step with SITE_URL in vite.config.ts.
    domains: ["flightworkly.com", "www.flightworkly.com"],
    compatibilityDate: "2026-12-17",
    assets: { runWorkerFirst: ["/api/*"], notFoundHandling: "404-page" },
    env: {
      // Created on the first deploy, because it has no id.
      DB: bindings.d1({ name: "agentic-docs-waitlist" }),
      SIGNUPS: bindings.rateLimit({ namespace: "1001", simple: { limit: 5, period: 60 } }),
    },
  },
});
