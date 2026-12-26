import { betterAuth } from "better-auth";
import { APIError } from "better-auth/api";
import { getMigrations } from "better-auth/db/migration";
import { emailOTP } from "better-auth/plugins/email-otp";
import { createTransport } from "nodemailer";
import { Pool } from "pg";
import { z } from "zod";
import type { RemoteFile } from "../shared/account.ts";

const DAY = 24 * 60 * 60;
/** Everything one account can keep. */
const MOST_BYTES = 1024 ** 3;
const CODE_MINUTES = 5;

export interface AccountSettings {
  databaseUrl: string;
  /** Where people open the app. */
  appUrl: string;
  secret: string;
  sendCode: (email: string, code: string) => Promise<void>;
  /** Addresses, or domains such as `@example.com`, that can have an account. Empty for everyone. */
  allowed?: string[];
  /** Requests to the server's AI per account and day. */
  aiLimit?: number;
  /** Whether a reverse proxy adds the address of the visitor. */
  isBehindProxy?: boolean;
}

export interface User {
  id: string;
  email: string;
}

/** Someone else saved a newer version, so this one can't take its place. */
export class ConflictError extends Error {}
export class FullError extends Error {}
export class WrongCodeError extends Error {}

const TABLES = `
  create table if not exists files (
    user_id text not null references "user" (id) on delete cascade,
    id uuid not null,
    version integer not null,
    content bytea,
    primary key (user_id, id)
  );
  create table if not exists ai_use (
    user_id text not null references "user" (id) on delete cascade,
    day date not null,
    requests integer not null,
    primary key (user_id, day)
  );
`;

export type Accounts = Awaited<ReturnType<typeof createAccounts>>;

/** Accounts and the files in them, in one Postgres database. People sign in with a code by email, so there are no passwords to keep. */
export async function createAccounts({ databaseUrl, appUrl, secret, sendCode, allowed = [], aiLimit = 200, isBehindProxy = false }: AccountSettings) {
  const database = new Pool({ connectionString: databaseUrl });
  // Without a listener, a lost connection that nobody is using would stop the server.
  database.on("error", (error) => console.error("The database connection was lost.", error));
  const auth = betterAuth({
    appName: "Agentic Docs",
    baseURL: appUrl,
    secret,
    database,
    session: { expiresIn: 60 * DAY, updateAge: DAY, freshAge: 0 },
    user: { deleteUser: { enabled: true } },
    // The routes of this app call it directly, limit the codes themselves and store no addresses of visitors.
    advanced: { ipAddress: { disableIpTracking: true } },
    telemetry: { enabled: false },
    plugins: [emailOTP({ otpLength: 8, expiresIn: CODE_MINUTES * 60, storeOTP: "hashed", sendVerificationOTP: ({ email, otp }) => sendCode(email, otp) })],
  });
  await (await getMigrations(auth.options)).runMigrations();
  await database.query(TABLES);

  return {
    isBehindProxy,
    aiLimit,

    allows: (email: string) => !allowed.length || allowed.some((entry) => (entry.startsWith("@") ? email.endsWith(entry) : email === entry)),

    async sendCode(email: string): Promise<void> {
      await sendCode(email, await auth.api.createVerificationOTP({ body: { email, type: "sign-in" } }));
    },

    /** Makes the account too when there is none. Returns the headers that keep the browser signed in. */
    async signIn(email: string, code: string): Promise<Headers> {
      try {
        return (await auth.api.signInEmailOTP({ body: { email, otp: code }, returnHeaders: true })).headers;
      } catch (error) {
        if (error instanceof APIError && error.statusCode < 500) throw new WrongCodeError("That code is wrong or has run out.", { cause: error });
        throw error;
      }
    },

    /** Who is asking, with headers that extend the session now and then. */
    async whoIs(headers: Headers): Promise<{ user: User | null; headers: Headers }> {
      const { response, headers: extended } = await auth.api.getSession({ headers, returnHeaders: true });
      return { user: response && { id: response.user.id, email: response.user.email }, headers: extended };
    },

    signOut: async (headers: Headers): Promise<Headers> => (await auth.api.signOut({ headers, returnHeaders: true })).headers,

    /** Deletes the account, its sessions and its files. */
    deleteAccount: async (headers: Headers): Promise<Headers> => (await auth.api.deleteUser({ headers, body: {}, returnHeaders: true })).headers,

    /** Counts a request to the server's AI, and tells whether it is still within the day's limit. */
    async countAi(user: User): Promise<boolean> {
      const { rows } = await database.query<{ requests: number }>(
        "insert into ai_use values ($1, current_date, 1) on conflict (user_id, day) do update set requests = ai_use.requests + 1 returning requests",
        [user.id],
      );
      return (rows[0]?.requests ?? 0) <= aiLimit;
    },

    /** Deleted files stay in the list, so that other devices delete them too. */
    async listFiles(user: User): Promise<RemoteFile[]> {
      return (await database.query<RemoteFile>("select id, version, content is null as deleted from files where user_id = $1", [user.id])).rows;
    },

    async loadFile(user: User, id: string): Promise<{ version: number; content: Buffer } | null> {
      const { rows } = await database.query<{ version: number; content: Buffer }>("select version, content from files where user_id = $1 and id = $2 and content is not null", [user.id, id]);
      return rows[0] ?? null;
    },

    /** Replaces version `base`, which is 0 for a new file. Null deletes it. Returns the new version. */
    async saveFile(user: User, id: string, base: number, content: Buffer | null): Promise<number> {
      if (content) {
        const { rows } = await database.query<{ used: string }>("select coalesce(sum(octet_length(content)), 0) as used from files where user_id = $1 and id <> $2", [user.id, id]);
        if (Number(rows[0]?.used) + content.length > MOST_BYTES) throw new FullError("Your account is full. Delete files you no longer need.");
      }
      const { rows } = await database.query<{ version: number }>(
        `insert into files (user_id, id, version, content) values ($1, $2, $3::integer + 1, $4)
         on conflict (user_id, id) do update set version = excluded.version, content = excluded.content where files.version = $3::integer
         returning version`,
        [user.id, id, base, content],
      );
      if (!rows[0]) throw new ConflictError("Another device saved this file first.");
      return rows[0].version;
    },

    close: () => database.end(),
  };
}

const Environment = z.object({
  DATABASE_URL: z.string().min(1),
  APP_URL: z.url({ protocol: /^https?$/ }),
  AUTH_SECRET: z.string().min(32),
});

/** Accounts as the environment sets them up, or null without a database. */
export async function readAccounts(env: NodeJS.ProcessEnv = process.env): Promise<Accounts | null> {
  if (!env.DATABASE_URL?.trim()) return null;
  const parsed = Environment.safeParse(env);
  if (!parsed.success) throw new Error("With DATABASE_URL, accounts also need APP_URL, the address where people open the app such as https://docs.example.com, and AUTH_SECRET with at least 32 characters. `openssl rand -hex 32` makes one.");
  const { DATABASE_URL: databaseUrl, APP_URL: appUrl, AUTH_SECRET: secret } = parsed.data;
  const aiLimit = env.AI_DAILY_LIMIT?.trim() ? Number(env.AI_DAILY_LIMIT) : undefined;
  if (aiLimit !== undefined && !(Number.isInteger(aiLimit) && aiLimit >= 0)) throw new Error("AI_DAILY_LIMIT has to be a whole number.");
  return createAccounts({
    databaseUrl,
    appUrl,
    secret,
    sendCode: await readMail(env, appUrl),
    allowed: (env.ALLOWED_EMAILS ?? "").toLowerCase().split(/[\s,]+/).filter(Boolean),
    ...(aiLimit !== undefined && { aiLimit }),
    isBehindProxy: env.TRUST_PROXY === "1",
  });
}

/** Any mail server will do. On this computer the log is enough. */
async function readMail({ SMTP_URL, MAIL_FROM }: NodeJS.ProcessEnv, appUrl: string): Promise<AccountSettings["sendCode"]> {
  if (!SMTP_URL?.trim()) {
    if (!["localhost", "127.0.0.1", "[::1]"].includes(new URL(appUrl).hostname)) throw new Error("People sign in with a code by email, so set SMTP_URL, such as smtps://user:password@mail.example.com, and MAIL_FROM.");
    return async (email, code) => console.log(`The code for ${email} is ${code}. Set SMTP_URL to send it by email.`);
  }
  if (!MAIL_FROM?.trim()) throw new Error("With SMTP_URL, set MAIL_FROM to the address that the codes come from.");
  const mail = createTransport(SMTP_URL);
  await mail.verify().catch((error: unknown) => {
    throw new Error(`The mail server in SMTP_URL doesn't answer or refuses the sign-in: ${error instanceof Error ? error.message : error}`);
  });
  return async (email, code) => {
    await mail.sendMail({
      from: MAIL_FROM,
      to: email,
      subject: `${code} is your code for Agentic Docs`,
      text: `Your code for Agentic Docs is ${code}. It works for ${CODE_MINUTES} minutes.\n\nIf you didn't ask for it, you can ignore this email.\n`,
    });
  };
}
