import { cpSync } from "node:fs";
import { getRequestListener } from "@hono/node-server";
import { cloudflare } from "@cloudflare/vite-plugin";
import react from "@vitejs/plugin-react";
import { defineConfig, type Plugin } from "vite";
import { readAccounts } from "./server/read-accounts.ts";
import { createApp } from "./server/app.ts";
import { readKey } from "./server/key.ts";

/** Serves the API from the Vite process, so development needs one command and one port. */
function api(): Plugin {
  return {
    name: "api",
    async configureServer(server) {
      const accounts = await readAccounts();
      server.httpServer?.on("close", () => void accounts?.close());
      const handle = getRequestListener(createApp({ key: readKey(), accounts }).fetch);
      server.middlewares.use((request, response, next) => {
        if (/^\/(api|v1)\//.test(request.url ?? "")) void handle(request, response);
        else next();
      });
    },
  };
}

/** pdf.js fetches fonts, character maps and image decoders by name at run time, so the build has to carry them. */
function pdfjsAssets(): Plugin {
  return {
    name: "pdfjs-assets",
    apply: "build",
    applyToEnvironment: ({ name }) => name === "client",
    closeBundle() {
      for (const folder of ["cmaps", "iccs", "standard_fonts", "wasm"]) {
        cpSync(`node_modules/pdfjs-dist/${folder}`, `${this.environment.config.build.outDir}/pdfjs/${folder}`, { recursive: true });
      }
    },
  };
}

/** In the mode `cloudflare`, which `cf` uses, server/worker.ts answers instead of the Node server. */
export default defineConfig(({ mode }) => ({
  plugins: [react(), mode === "cloudflare" ? cloudflare() : api(), pdfjsAssets()],
  server: { host: "127.0.0.1", port: 5180, strictPort: true },
  // These packages find their workers and WASM relative to their own files.
  optimizeDeps: {
    exclude: ["@extend-ai/react-xlsx", "@extend-ai/react-xlsx/vanilla", "@extend-ai/react-xlsx/internal", "@extend-ai/react-docx", "@extend-ai/react-pptx"],
    include: ["react", "react-dom", "react-dom/client", "react-dom/server", "react/jsx-runtime", "@extend-ai/react-docx > utif"],
  },
  worker: { format: "es" },
}));
