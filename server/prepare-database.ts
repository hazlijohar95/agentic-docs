import { createAccounts } from "./accounts.ts";

/** Makes or updates the tables before a deploy, because a Worker would have to look for them on every request. */
const { DATABASE_URL: databaseUrl, AUTH_SECRET: secret } = process.env;
if (!databaseUrl || !secret || secret.length < 32) throw new Error("Set DATABASE_URL, and AUTH_SECRET with at least 32 characters.");
const accounts = await createAccounts({ databaseUrl, secret, appUrl: "http://localhost", sendCode: async () => {} });
await accounts.close();
console.log("The database is ready.");
