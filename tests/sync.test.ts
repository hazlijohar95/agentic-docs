import "fake-indexeddb/auto";
import { PGlite } from "@electric-sql/pglite";
import { PGLiteSocketServer } from "@electric-sql/pglite-socket";
import { IDBFactory } from "fake-indexeddb";
import { afterAll, afterEach, beforeAll, beforeEach, expect, test, vi } from "vitest";
import { ServerInfo } from "../shared/account.ts";
import { type Accounts, type AccountSettings, createAccounts, readAccounts } from "../server/accounts.ts";
import { createApp } from "../server/app.ts";
import type { SavedOutput, SavedWorkbook } from "../src/lib/saved.ts";

const URL_BASE = "http://localhost";
const codes = new Map<string, string>();
let settings: AccountSettings;
let accounts: Accounts;
let server: PGLiteSocketServer;
let database: PGlite;

beforeAll(async () => {
  database = await PGlite.create();
  const port = 20_000 + (process.pid % 20_000);
  server = new PGLiteSocketServer({ db: database, port, maxConnections: 20 });
  await server.start();
  settings = { databaseUrl: `postgres://postgres@127.0.0.1:${port}/postgres`, appUrl: URL_BASE, secret: "a".repeat(32), sendCode: async (email, code) => void codes.set(email, code), aiLimit: 2 };
  accounts = await createAccounts(settings);
}, 30_000);
afterAll(async () => {
  await accounts.close();
  await server.stop();
  await database.close();
});
beforeEach(() => void vi.spyOn(console, "error").mockImplementation(() => {}));
afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

const ask = vi.fn(async () => ({ text: "Hi", calls: [], raw: null }));
const newApp = (options: Partial<AccountSettings> = {}) => createApp({ key: "k".repeat(24), accounts: Object.assign(Object.create(accounts) as Accounts, options), model: { ask, recipient: "Test" } });

/** A browser of its own: files, cookies and a copy of the app's modules. */
async function openBrowser(app = newApp()) {
  const storage = new IDBFactory();
  const cookies = new Map<string, string>();
  let isOnline = true;
  const request = async (path: string, init: RequestInit = {}) => {
    if (!isOnline) throw new TypeError("offline");
    const headers = new Headers(init.headers);
    headers.set("Origin", URL_BASE);
    if (cookies.size) headers.set("Cookie", [...cookies].map(([name, value]) => `${name}=${value}`).join("; "));
    const response = await app.request(`${URL_BASE}${path}`, { ...init, headers });
    for (const cookie of response.headers.getSetCookie()) {
      const [, name, value] = /^([^=]+)=([^;]*)/.exec(cookie) ?? [];
      if (!name) continue;
      if (value) cookies.set(name, value);
      else cookies.delete(name);
    }
    return response;
  };
  vi.resetModules();
  const [saved, sync, account] = await Promise.all([import("../src/lib/saved.ts"), import("../src/lib/sync.ts"), import("../src/lib/account.ts")]);
  /** Only one browser is at work at a time, so the globals can be those of whoever is asked. */
  const use = <T>(work: () => Promise<T>): Promise<T> => {
    vi.stubGlobal("indexedDB", storage);
    vi.stubGlobal("fetch", request);
    return work();
  };
  const info = async () => ServerInfo.parse(await (await request("/api/server")).json());
  return {
    request,
    info,
    cookies,
    setOnline: (value: boolean) => void (isOnline = value),
    signIn: (email: string) =>
      use(async () => {
        await account.askForCode(email);
        await account.signIn(email, codes.get(email.toLowerCase())!);
      }),
    account: <T>(work: (api: typeof account) => Promise<T>) => use(() => work(account)),
    files: <T>(work: (api: typeof saved) => Promise<T>) => use(() => work(saved)),
    sync: (open: string[] = []) => use(async () => sync.syncFiles(account.accountFiles, (await info()).user!.id, (id) => open.includes(id))),
    names: () => use(async () => (await saved.listFiles()).map(({ fileName }) => fileName).sort()),
  };
}
type Browser = Awaited<ReturnType<typeof openBrowser>>;

let people = 0;
const newEmail = () => `person${(people += 1)}@example.com`;
const id = () => crypto.randomUUID();
const memo = (id: string, fileName: string): Omit<SavedOutput, "savedAt"> => ({ kind: "document", id, fileName, file: new Blob([fileName], { type: "text/x" }), source: "w" });
const save = (browser: Browser, id: string, fileName: string) =>
  browser.files(async ({ listFiles, saveFile }) => saveFile(memo(id, fileName), (await listFiles()).find((file) => file.id === id)?.savedAt ?? null));
const CLEAN = { newer: [], refused: [], foreign: 0, isComplete: true };

async function openTwo() {
  const email = newEmail();
  const [laptop, phone] = [await openBrowser(), await openBrowser()];
  await laptop.signIn(email);
  await phone.signIn(email.toUpperCase());
  return { laptop, phone };
}

test("someone signs in with a code, which works once", async () => {
  const browser = await openBrowser();
  const email = newEmail();
  expect(await browser.info()).toEqual({ recipient: "Test", accounts: true, user: null });
  await browser.account(({ askForCode }) => askForCode(email));
  const code = codes.get(email)!;
  expect(code).toMatch(/^\d{8}$/);
  await expect(browser.account(({ signIn }) => signIn(email, code === "00000000" ? "00000001" : "00000000"))).rejects.toThrow("wrong or has run out");
  await browser.account(({ signIn }) => signIn(email, code));
  expect((await browser.info()).user?.email).toBe(email);
  expect([...browser.cookies.keys()]).toHaveLength(1);
  await expect((await openBrowser()).account(({ signIn }) => signIn(email, code))).rejects.toThrow("wrong or has run out");
  const old = new Map(browser.cookies);
  await browser.account(({ signOut }) => signOut());
  expect((await browser.info()).user).toBeNull();
  // A copy of the cookie is worth nothing after that.
  for (const [name, value] of old) browser.cookies.set(name, value);
  expect((await browser.info()).user).toBeNull();
  await expect(browser.account(({ accountFiles }) => accountFiles.list())).rejects.toThrow("signed out");
});

test("guessing a code and flooding an inbox end soon", async () => {
  const browser = await openBrowser();
  const email = newEmail();
  await browser.account(({ askForCode }) => askForCode(email));
  const code = codes.get(email)!;
  for (let guess = 0; guess < 4; guess += 1) await expect(browser.account(({ signIn }) => signIn(email, String((Number(code) + 1 + guess) % 1e8).padStart(8, "0")))).rejects.toThrow("wrong");
  await expect(browser.account(({ signIn }) => signIn(email, code))).rejects.toThrow("wrong or has run out");
  for (let more = 0; more < 5; more += 1) await browser.account(({ askForCode }) => askForCode(email));
  await expect(browser.account(({ askForCode }) => askForCode(email))).rejects.toThrow("Too many codes");
  await expect(browser.account(({ askForCode }) => askForCode("nobody"))).rejects.toThrow("full email address");
});

test("a server can keep accounts to its own people, and says so when the mail fails", async () => {
  const closed = await openBrowser(newApp({ allows: (email: string) => email.endsWith("@acme.com") } as Partial<AccountSettings>));
  await expect(closed.account(({ askForCode }) => askForCode("a@example.com"))).rejects.toThrow("can't have an account here");
  const broken = await openBrowser(newApp({ sendCode: async () => Promise.reject(new Error("smtp")) }));
  await expect(broken.account(({ askForCode }) => askForCode("a@example.com"))).rejects.toThrow("could not be sent");
});

test("other websites can't act for someone who is signed in", async () => {
  const browser = await openBrowser();
  await browser.signIn(newEmail());
  const app = newApp();
  const cookie = [...browser.cookies].map(([name, value]) => `${name}=${value}`).join("; ");
  const answer = await app.request(`${URL_BASE}/api/account/session`, { method: "DELETE", headers: { Origin: "https://evil.example", Cookie: cookie, "Content-Type": "text/plain" } });
  expect(answer.status).toBe(403);
  expect((await browser.info()).user).not.toBeNull();
  const signedIn = await browser.request("/api/account/code", { method: "POST", body: "{}", headers: { "Content-Type": "application/json" } });
  expect(signedIn.headers.get("Access-Control-Allow-Origin")).toBeNull();
});

test("a workbook goes to the account and comes back whole on another device", async () => {
  const { laptop, phone } = await openTwo();
  const workbook: Omit<SavedWorkbook, "savedAt"> = {
    kind: "workbook",
    id: id(),
    fileName: "Sales.xlsx",
    file: new Blob([new Uint8Array([1, 2, 0, 255])]),
    sheet: "Sales",
    documents: [{ id: "d", name: "receipt.pdf", blob: new Blob(["%PDF"], { type: "application/pdf" }) }],
    sourcedCells: [],
    differences: [],
    lost: ["macros"],
  };
  const { savedAt } = await laptop.files(({ saveFile }) => saveFile(workbook, null));
  expect(await laptop.sync()).toEqual(CLEAN);
  expect(await phone.sync()).toEqual(CLEAN);
  const { file, documents, ...rest } = await phone.files(({ loadWorkbook }) => loadWorkbook(workbook.id));
  const { file: _, documents: __, ...expected } = workbook;
  expect(rest).toEqual({ ...expected, savedAt });
  expect(new Uint8Array(await file.arrayBuffer())).toEqual(new Uint8Array([1, 2, 0, 255]));
  expect([documents[0]?.name, documents[0]?.blob.type, await documents[0]?.blob.text()]).toEqual(["receipt.pdf", "application/pdf", "%PDF"]);
});

test("changes and deletions go both ways", async () => {
  const { laptop, phone } = await openTwo();
  const [a, b] = [id(), id()];
  await save(laptop, a, "a1");
  await save(laptop, b, "b1");
  await laptop.sync();
  await phone.sync();
  await save(phone, a, "a2");
  await phone.files(({ deleteFile }) => deleteFile(b));
  expect(await phone.sync()).toEqual(CLEAN);
  expect(await laptop.sync()).toEqual(CLEAN);
  expect(await laptop.names()).toEqual(["a2"]);
  // Nothing comes back by itself.
  await phone.sync();
  expect(await phone.names()).toEqual(["a2"]);
});

test("when both changed a file, both versions stay", async () => {
  const { laptop, phone } = await openTwo();
  const a = id();
  await save(laptop, a, "plan.docx");
  await laptop.sync();
  await phone.sync();
  await save(laptop, a, "laptop.docx");
  await save(phone, a, "phone.docx");
  await laptop.sync();
  expect(await phone.sync()).toEqual(CLEAN);
  expect(await phone.names()).toEqual(["laptop.docx", "phone (other version).docx"]);
  await laptop.sync();
  expect(await laptop.names()).toEqual(["laptop.docx", "phone (other version).docx"]);
});

test("an edit wins from a deletion on another device", async () => {
  const { laptop, phone } = await openTwo();
  const [a, b] = [id(), id()];
  await save(laptop, a, "a1");
  await save(laptop, b, "b1");
  await laptop.sync();
  await phone.sync();
  await laptop.files(({ deleteFile }) => deleteFile(a));
  await save(laptop, b, "b2");
  await save(phone, a, "a2");
  await phone.files(({ deleteFile }) => deleteFile(b));
  await laptop.sync();
  await phone.sync();
  await laptop.sync();
  expect([await laptop.names(), await phone.names()]).toEqual([["a2", "b2"], ["a2", "b2"]]);
});

test("an open file is never replaced under someone's hands", async () => {
  const { laptop, phone } = await openTwo();
  const [a, b] = [id(), id()];
  await save(laptop, a, "a1");
  await save(laptop, b, "b1");
  await laptop.sync();
  await phone.sync();
  await save(laptop, a, "a2");
  await laptop.files(({ deleteFile }) => deleteFile(b));
  await laptop.sync();
  expect(await phone.sync([a, b])).toEqual({ ...CLEAN, newer: [a], isComplete: false });
  expect(await phone.names()).toEqual(["a1", "b1"]);
  expect(await phone.sync()).toEqual(CLEAN);
  expect(await phone.names()).toEqual(["a2"]);
});

test("an answer that got lost doesn't leave a second copy", async () => {
  const { laptop } = await openTwo();
  const a = id();
  await save(laptop, a, "a1");
  await laptop.sync();
  const mark = await laptop.files(async ({ readSyncState }) => (await readSyncState()).marks.get(a)!);
  await save(laptop, a, "a2");
  await laptop.sync();
  await laptop.files(({ putMark }) => putMark(mark));
  expect(await laptop.sync()).toEqual(CLEAN);
  expect(await laptop.names()).toEqual(["a2"]);
});

test("work goes on offline and is sent later", async () => {
  const { laptop, phone } = await openTwo();
  laptop.setOnline(false);
  await save(laptop, id(), "offline");
  const { user } = await phone.info();
  await expect(laptop.account(({ accountFiles }) => accountFiles.list())).rejects.toThrow("Check your connection");
  laptop.setOnline(true);
  expect(user).not.toBeNull();
  await laptop.sync();
  await phone.sync();
  expect(await phone.names()).toEqual(["offline"]);
});

test("the next person at a computer gets nothing from the one before", async () => {
  const browser = await openBrowser();
  await browser.signIn(newEmail());
  const first = (await browser.info()).user!.id;
  const [a, b] = [id(), id()];
  await save(browser, a, "in the account");
  await browser.sync();
  await save(browser, b, "not sent yet");
  await browser.account(({ signOut }) => signOut());
  await browser.files(({ clearAccount }) => clearAccount(first));
  expect(await browser.names()).toEqual(["not sent yet"]);
  await browser.signIn(newEmail());
  expect(await browser.sync()).toEqual({ ...CLEAN, foreign: 1 });
  expect(await browser.account(({ accountFiles }) => accountFiles.list())).toEqual([]);
});

test("nobody can read, replace or delete someone else's file", async () => {
  const [owner, other] = [await openBrowser(), await openBrowser()];
  await owner.signIn(newEmail());
  await other.signIn(newEmail());
  const a = id();
  await save(owner, a, "secret");
  await owner.sync();
  await expect(other.account(({ accountFiles }) => accountFiles.load(a))).rejects.toThrow("no such file");
  await other.account(({ accountFiles }) => accountFiles.save(a, 1, null));
  await other.account(({ accountFiles }) => accountFiles.save(a, 0, new Uint8Array([1])));
  const mine = await owner.account(({ accountFiles }) => accountFiles.load(a));
  expect(mine.version).toBe(1);
  expect(mine.bytes.length).toBeGreaterThan(1);
  expect((await owner.request("/api/files/not-an-id")).status).toBe(404);
  expect((await owner.request(`/api/files/${a}`, { method: "PUT", body: "x" })).status).toBe(400);
});

test("a deleted account is gone with its files, and those in the browser can go to a new one", async () => {
  const browser = await openBrowser();
  const email = newEmail();
  await browser.signIn(email);
  const user = (await browser.info()).user!.id;
  await save(browser, id(), "kept");
  await browser.sync();
  await browser.account(({ deleteAccount }) => deleteAccount());
  await browser.files(({ forgetAccount }) => forgetAccount(user));
  expect((await browser.info()).user).toBeNull();
  expect((await database.query("select 1 from files where user_id = $1", [user])).rows).toEqual([]);
  expect((await database.query(`select 1 from "session" where "userId" = $1`, [user])).rows).toEqual([]);
  await browser.signIn(email);
  expect((await browser.info()).user!.id).not.toBe(user);
  expect(await browser.sync()).toEqual(CLEAN);
  expect(await browser.names()).toEqual(["kept"]);
});

test("the server's AI is for people with an account, up to a limit a day", async () => {
  const browser = await openBrowser();
  const talk = () => browser.request("/api/assistant", { method: "POST", body: JSON.stringify({ messages: [{ role: "user", text: "Hi" }] }), headers: { "Content-Type": "application/json" } });
  expect((await talk()).status).toBe(401);
  expect(ask).not.toHaveBeenCalled();
  await browser.signIn(newEmail());
  const answers = [await talk(), await talk(), await talk()];
  await Promise.all(answers.map((answer) => answer.text()));
  expect(answers.map(({ status }) => status)).toEqual([200, 200, 429]);
  expect(ask).toHaveBeenCalledTimes(2);
});

test("half-filled settings stop the server", async () => {
  expect(await readAccounts({})).toBeNull();
  const env = { DATABASE_URL: settings.databaseUrl, APP_URL: "https://docs.example.com", AUTH_SECRET: "a".repeat(32) };
  await expect(readAccounts({ ...env, AUTH_SECRET: "short" })).rejects.toThrow("AUTH_SECRET");
  await expect(readAccounts({ ...env, APP_URL: "docs.example.com" })).rejects.toThrow("APP_URL");
  await expect(readAccounts(env)).rejects.toThrow("SMTP_URL");
  await expect(readAccounts({ ...env, SMTP_URL: "smtp://127.0.0.1:1" })).rejects.toThrow("MAIL_FROM");
  await expect(readAccounts({ ...env, AI_DAILY_LIMIT: "many" })).rejects.toThrow("AI_DAILY_LIMIT");
});
