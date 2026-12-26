import { defineConfig } from "cf/config";

/** The app on its own at a public address. It has no server, so files stay in the browser and people bring their own model. */
export default defineConfig({
  // The account that has the domain.
  accountId: "9c006d850453ab5c068f5688d138521b",
  worker: {
    name: "agentic-docs-app",
    domains: ["app.flightworkly.com"],
    compatibilityDate: "2026-12-17",
    // A wrong address has to fail. The app keeps its own addresses behind a #.
    assets: { notFoundHandling: "none" },
  },
});
