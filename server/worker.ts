import { Hono } from "hono";
import { csrf } from "hono/csrf";
import type { ServerInfo } from "../shared/account.ts";
import { createAccountRoutes, identify, type WithUser } from "./account-routes.ts";
import { codeEmail, openAccounts, readAllowed } from "./accounts.ts";

interface Env {
  DATABASE_URL: string;
  AUTH_SECRET: string;
  ALLOWED_EMAILS: string;
  MAIL_FROM: string;
  EMAIL: { send: (message: { from: string; to: string; subject: string; text: string }) => Promise<unknown> };
}

/** A Worker has 128 MB for everything it does at once. */
const FILE_LIMIT = 20 * 1024 * 1024;

/** The accounts on Cloudflare Workers. The app is static files there, people bring their own model, and there is no /v1. */
export default {
  async fetch(request: Request, env: Env, context: { waitUntil: (work: Promise<unknown>) => void }): Promise<Response> {
    // A connection belongs to the request that opened it.
    const accounts = openAccounts({
      databaseUrl: env.DATABASE_URL,
      appUrl: new URL(request.url).origin,
      secret: env.AUTH_SECRET,
      sendCode: async (email, code) => void (await env.EMAIL.send({ from: env.MAIL_FROM, to: email, ...codeEmail(code) })),
      allowed: readAllowed(env.ALLOWED_EMAILS),
      visitorHeader: "CF-Connecting-IP",
      fileLimit: FILE_LIMIT,
    });
    try {
      const app = new Hono<WithUser>();
      app.use("*", csrf());
      app.use("/api/server", identify(accounts));
      app.get("/api/server", (c) => c.json({ recipient: null, accounts: true, user: c.get("user") } satisfies ServerInfo));
      app.route("/api", createAccountRoutes(accounts));
      return await app.fetch(request);
    } finally {
      context.waitUntil(accounts.close());
    }
  },
};
