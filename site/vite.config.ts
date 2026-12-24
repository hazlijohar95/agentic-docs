import { cloudflare } from "@cloudflare/vite-plugin";
import { defineConfig, type Plugin } from "vite";
import { SLOTS } from "./src/demo/slots.ts";

/** Where the page is published, such as "https://example.com". Link previews need full addresses, so without it they have no picture. */
const SITE_URL = "https://flightworkly.com";

/** Writes the demos into the page when it is built, so they are there before any script runs. */
function prerender(): Plugin {
  return {
    name: "prerender",
    transformIndexHtml: (html, { path }) => ({
      html: html.replace(/<!--slot:([\w-]+)-->/g, (_, name: string) => {
        const slot = SLOTS[name];
        if (slot === undefined) throw new Error(`index.html has a slot called ${name}, but src/demo/slots.ts doesn't.`);
        return slot;
      }),
      tags:
        SITE_URL && path === "/index.html"
          ? [
              { tag: "link", attrs: { rel: "canonical", href: `${SITE_URL}/` } },
              { tag: "meta", attrs: { property: "og:url", content: `${SITE_URL}/` } },
              { tag: "meta", attrs: { property: "og:image", content: `${SITE_URL}/og.png` } },
              { tag: "meta", attrs: { name: "twitter:card", content: "summary_large_image" } },
            ]
          : [],
    }),
  };
}

export default defineConfig({
  plugins: [prerender(), cloudflare()],
  // Older targets would settle light-dark() once for the whole page, but the dark panels switch it for themselves.
  build: { cssTarget: ["chrome123", "firefox120", "safari17.5"] },
  environments: { client: { build: { rollupOptions: { input: ["index.html", "404.html"] } } } },
  server: { host: "127.0.0.1", port: 5190, strictPort: true, fs: { allow: [".."] } },
});
