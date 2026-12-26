import { bindings, defineConfig } from "cf/config";

/** The app at a public address: static files, with a Worker for the accounts. */
export default defineConfig({
  // The account that has the domain.
  accountId: "9c006d850453ab5c068f5688d138521b",
  worker: {
    name: "agentic-docs-app",
    entrypoint: "./server/worker.ts",
    domains: ["app.flightworkly.com"],
    compatibilityDate: "2026-12-17",
    // A wrong address has to fail. The app keeps its own addresses behind a #.
    assets: { runWorkerFirst: ["/api/*"], notFoundHandling: "none" },
    // Next to the database, because one request can ask it several things.
    placement: { region: "aws:ap-southeast-1" },
    env: {
      DATABASE_URL: bindings.secret(),
      AUTH_SECRET: bindings.secret(),
      ALLOWED_EMAILS: bindings.secret(),
      MAIL_FROM: bindings.text("docs@flightworkly.com"),
      EMAIL: bindings.sendEmail({ allowedSenderAddresses: ["docs@flightworkly.com"] }),
    },
  },
});
