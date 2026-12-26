import { createTransport } from "nodemailer";
import { z } from "zod";
import { type Accounts, type AccountSettings, codeEmail, createAccounts, readAllowed } from "./accounts.ts";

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
    allowed: readAllowed(env.ALLOWED_EMAILS),
    ...(aiLimit !== undefined && { aiLimit }),
    ...(env.TRUST_PROXY === "1" && { visitorHeader: "X-Forwarded-For" }),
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
    await mail.sendMail({ from: MAIL_FROM, to: email, ...codeEmail(code) });
  };
}
