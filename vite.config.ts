import { cpSync } from "node:fs";
import { getRequestListener } from "@hono/node-server";
import react from "@vitejs/plugin-react";
import { defineConfig, type Plugin } from "vite";
import { createApp } from "./server/app.ts";

/** Serves the API from the Vite process, so development needs one command and one port. */
function api(): Plugin {
  return {
    name: "api",
    configureServer(server) {
      const handle = getRequestListener(createApp().fetch);
      server.middlewares.use((request, response, next) => {
        if (request.url?.startsWith("/api/")) void handle(request, response);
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
    closeBundle() {
      for (const folder of ["cmaps", "iccs", "standard_fonts", "wasm"]) {
        cpSync(`node_modules/pdfjs-dist/${folder}`, `dist/pdfjs/${folder}`, { recursive: true });
      }
    },
  };
}

export default defineConfig({
  plugins: [react(), api(), pdfjsAssets()],
  server: { host: "127.0.0.1", port: 5180, strictPort: true },
  // The spreadsheet package resolves its worker and WASM relative to its own files.
  optimizeDeps: {
    exclude: ["@extend-ai/react-xlsx", "@extend-ai/react-xlsx/vanilla", "@extend-ai/react-xlsx/internal"],
    include: ["react", "react-dom", "react-dom/client", "react/jsx-runtime"],
  },
  worker: { format: "es" },
});
