import { getConnInfo } from "@hono/node-server/conninfo";
import { type Context, Hono, type MiddlewareHandler } from "hono";
import { bodyLimit } from "hono/body-limit";
import { z } from "zod";
import { MAX_SYNC_BYTES } from "../shared/account.ts";
import { type Accounts, ConflictError, FullError, type User, WrongCodeError } from "./accounts.ts";

export interface WithUser {
  Variables: { user: User | null };
}

const HOUR = 60 * 60 * 1000;
/** For each hour. One visitor uses up only their own share of an address, so they can't keep its owner from signing in. */
const [CODES, CODES_PER_VISITOR, CODES_PER_ADDRESS, TRIES] = [6, 30, 60, 20];
const Email = z.object({ email: z.email().max(254) });
const Code = Email.extend({ code: z.string().regex(/^\d{8}$/) });
const Id = z.uuid();

/** Tells the routes after it who is asking. */
export const identify = (accounts: Accounts): MiddlewareHandler<WithUser> => async (c, next) => {
  const { user, headers } = await accounts.whoIs(c.req.raw.headers);
  c.set("user", user);
  await next();
  pass(c, headers);
};

/** The server's AI costs money, so with accounts it is for people who have one, up to a limit. */
export const limitAi = (accounts: Accounts): MiddlewareHandler<WithUser> => async (c, next) => {
  const user = c.get("user");
  if (!user) return c.json({ message: "Sign in on the home page to use this app's AI, or choose Change model to use your own key." }, 401);
  if (!(await accounts.countAi(user))) return c.json({ message: `That was the last of today's ${accounts.aiLimit} AI requests. Choose Change model to go on with your own key.` }, 429);
  await next();
};

/** Signing in and out, and the files of an account. */
export function createAccountRoutes(accounts: Accounts) {
  const routes = new Hono<WithUser>();
  const canAsk = createLimit(CODES, HOUR);
  const canAskMore = createLimit(CODES_PER_VISITOR, HOUR);
  const isAddressFree = createLimit(CODES_PER_ADDRESS, HOUR);
  const canTry = createLimit(TRIES, HOUR);

  routes.use("*", async (c, next) => {
    await next();
    c.header("Cache-Control", "no-store");
  });

  routes.post("/account/code", async (c) => {
    const request = await readJson(c, Email);
    if (!request) return c.json({ message: "Enter a full email address." }, 400);
    const email = request.email.toLowerCase();
    if (!accounts.allows(email)) return c.json({ message: "This address can't have an account here. Ask whoever runs this server." }, 403);
    // Three tries for each code and few codes an hour leave no room for guessing, or for flooding someone's inbox.
    const visitor = visitorOf(c, accounts.isBehindProxy);
    if (!canAskMore(visitor) || !canAsk(`${visitor} ${email}`) || !isAddressFree(email)) return c.json({ message: "Too many codes were asked for. Try again in an hour." }, 429);
    try {
      await accounts.sendCode(email);
    } catch (error) {
      console.error(error);
      return c.json({ message: "The code could not be sent. Try again later." }, 502);
    }
    return c.json({ ok: true });
  });

  routes.post("/account/session", async (c) => {
    const request = await readJson(c, Code);
    if (!request) return c.json({ message: "Enter the 8 digits from the email." }, 400);
    // Wrong tries use up the code of whoever it was sent to.
    if (!canTry(visitorOf(c, accounts.isBehindProxy))) return c.json({ message: "Too many codes were tried. Try again in an hour." }, 429);
    try {
      pass(c, await accounts.signIn(request.email.toLowerCase(), request.code));
      return c.json({ ok: true });
    } catch (error) {
      if (!(error instanceof WrongCodeError)) throw error;
      return c.json({ message: `${error.message} Try again, or ask for a new one.` }, 401);
    }
  });

  const signedIn: MiddlewareHandler<{ Variables: { user: User } }> = async (c, next) => {
    const { user, headers } = await accounts.whoIs(c.req.raw.headers);
    // Another tab can still be at work for the person who was signed in before.
    if (!user || (c.req.header("X-Account") ?? user.id) !== user.id) return c.json({ message: "You are signed out. Sign in again." }, 401);
    c.set("user", user);
    await next();
    pass(c, headers);
  };

  routes.delete("/account/session", async (c) => {
    pass(c, await accounts.signOut(c.req.raw.headers));
    return c.json({ ok: true });
  });
  routes.delete("/account", async (c) => {
    const { user } = await accounts.whoIs(c.req.raw.headers);
    if (!user) return c.json({ message: "You are signed out. Sign in again." }, 401);
    pass(c, await accounts.deleteAccount(c.req.raw.headers));
    return c.json({ ok: true });
  });

  const files = new Hono<{ Variables: { user: User } }>();
  files.use("*", signedIn);
  files.get("/", async (c) => c.json(await accounts.listFiles(c.get("user"))));
  files.use("/:id", async (c, next) => (Id.safeParse(c.req.param("id")).success ? next() : c.json({ message: "There is no such file." }, 404)));
  files.get("/:id", async (c) => {
    const file = await accounts.loadFile(c.get("user"), c.req.param("id"));
    if (!file) return c.json({ message: "There is no such file." }, 404);
    return c.body(new Uint8Array(file.content), 200, { "Content-Type": "application/octet-stream", "X-Content-Type-Options": "nosniff", "X-Version": String(file.version) });
  });
  files.put("/:id", bodyLimit({ maxSize: MAX_SYNC_BYTES, onError: (c) => c.json({ message: "It is too large for your account." }, 413) }), async (c) => save(c, Buffer.from(await c.req.arrayBuffer())));
  files.delete("/:id", (c) => save(c, null));

  const save = async (c: Context<{ Variables: { user: User } }>, content: Buffer | null) => {
    // Without the version it was made from, a save could wipe out what another device saved.
    const base = /^\d{1,9}$/.exec(c.req.header("X-Version") ?? "")?.[0];
    if (base === undefined || content?.length === 0) return c.json({ message: "Send the file, and the version it replaces in X-Version." }, 400);
    try {
      return c.json({ version: await accounts.saveFile(c.get("user"), c.req.param("id") ?? "", Number(base), content) });
    } catch (error) {
      if (error instanceof ConflictError) return c.json({ message: error.message }, 409);
      if (error instanceof FullError) return c.json({ message: error.message }, 507);
      throw error;
    }
  };
  routes.route("/files", files);
  return routes;
}

async function readJson<T>(c: Context, schema: z.ZodType<T>): Promise<T | null> {
  return schema.safeParse(await c.req.json().catch(() => null)).data ?? null;
}

/** Hands the cookies of the session to the browser. */
function pass(c: Context, headers: Headers) {
  for (const cookie of headers.getSetCookie()) c.header("Set-Cookie", cookie, { append: true });
}

function visitorOf(c: Context, isBehindProxy: boolean): string {
  // The last address is the one the proxy added. Those before it can be made up.
  if (isBehindProxy) return c.req.header("X-Forwarded-For")?.split(",").at(-1)?.trim() ?? "";
  try {
    return getConnInfo(c).remote.address ?? "";
  } catch {
    return "";
  }
}

/** Counts in memory, so a restart starts again. */
function createLimit(most: number, period: number) {
  const used = new Map<string, { count: number; until: number }>();
  return (key: string): boolean => {
    const now = Date.now();
    for (const [other, { until }] of used) if (until <= now) used.delete(other);
    const entry = used.get(key) ?? { count: 0, until: now + period };
    entry.count += 1;
    used.set(key, entry);
    return entry.count <= most;
  };
}
