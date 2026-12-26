import { createHmac } from "node:crypto";
import { betterAuth } from "better-auth";
import { APIError } from "better-auth/api";
import { getMigrations } from "better-auth/db/migration";
import { emailOTP } from "better-auth/plugins/email-otp";
import { Pool } from "pg";
import { MAX_SYNC_BYTES, type RemoteFile } from "../shared/account.ts";

const DAY = 24 * 60 * 60;
/** Everything one account can keep. */
const MOST_BYTES = 1024 ** 3;
const PIECE_BYTES = 4 * 1024 ** 2;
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
  /** The header in which a proxy adds the address of the visitor. Without a proxy visitors could make it up. */
  visitorHeader?: string;
  /** The largest file, with its documents. */
  fileLimit?: number;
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
  create table if not exists limits (
    key text primary key,
    used integer not null,
    until timestamptz not null
  );
`;

/** Addresses and domains from a setting, separated by commas or spaces. */
export const readAllowed = (setting = ""): string[] => setting.toLowerCase().split(/[\s,]+/).filter(Boolean);

/** The email with a code. */
export const codeEmail = (code: string) => ({
  subject: `${code} is your code for Agentic Docs`,
  text: `Your code for Agentic Docs is ${code}. It works for ${CODE_MINUTES} minutes.\n\nIf you didn't ask for it, you can ignore this email.\n`,
});

export type Accounts = ReturnType<typeof openAccounts>;

/** Opens the accounts, and makes or updates the tables first. */
export async function createAccounts(settings: AccountSettings): Promise<Accounts> {
  const accounts = openAccounts(settings);
  await accounts.prepare();
  return accounts;
}

/** Accounts and the files in them, in one Postgres database. People sign in with a code by email, so there are no passwords to keep. */
export function openAccounts({ databaseUrl, appUrl, secret, sendCode, allowed = [], aiLimit = 200, visitorHeader, fileLimit = MAX_SYNC_BYTES }: AccountSettings) {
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

  return {
    visitorHeader,
    aiLimit,
    fileLimit,

    async prepare(): Promise<void> {
      await (await getMigrations(auth.options)).runMigrations();
      await database.query(TABLES);
    },

    /** Counts one more use of `key`, and tells whether it is within what an hour allows. A key can hold an address, so only its hash is kept. */
    async isWithin(most: number, key: string): Promise<boolean> {
      await database.query("delete from limits where until <= now()");
      const { rows } = await database.query<{ used: number }>(
        "insert into limits values ($1, 1, now() + interval '1 hour') on conflict (key) do update set used = limits.used + 1 returning used",
        [createHmac("sha256", secret).update(key).digest("base64url")],
      );
      return (rows[0]?.used ?? 0) <= most;
    },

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

    /** Reads a piece at a time, because the driver gets each one as text of twice its size. */
    async loadFile(user: User, id: string): Promise<{ version: number; content: Uint8Array<ArrayBuffer> } | null> {
      const { rows } = await database.query<{ version: number; size: number }>("select version, octet_length(content) as size from files where user_id = $1 and id = $2 and content is not null", [user.id, id]);
      if (!rows[0]) return null;
      const { version, size } = rows[0];
      const content = new Uint8Array(size);
      for (let at = 0; at < size; at += PIECE_BYTES) {
        const { rows: pieces } = await database.query<{ piece: Buffer }>("select substring(content from $4::integer for $5::integer) as piece from files where user_id = $1 and id = $2 and version = $3 and content is not null", [user.id, id, version, at + 1, PIECE_BYTES]);
        // Another device saved it in the meantime.
        if (!pieces[0]) return this.loadFile(user, id);
        content.set(pieces[0].piece, at);
      }
      return { version, content };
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
