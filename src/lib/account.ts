import { z } from "zod";
import { MAX_SYNC_BYTES, RemoteFile, ServerInfo } from "../../shared/account.ts";
import { FileRefused } from "./parcel.ts";
import type { Remote } from "./sync.ts";

/** The session has ended, here or on another device. */
export class SignedOutError extends Error {}

async function send(path: string, init?: RequestInit): Promise<Response> {
  const response = await fetch(`/api${path}`, init).catch((cause: unknown) => {
    throw new Error("Couldn't reach the server. Check your connection.", { cause });
  });
  if (response.ok || response.status === 409) return response;
  const message = z.object({ message: z.string() }).safeParse(await response.json().catch(() => null)).data?.message ?? `The server returned ${response.status}.`;
  if (response.status === 401 && path !== "/account/session") throw new SignedOutError(message);
  throw [413, 507].includes(response.status) ? new FileRefused(message) : new Error(message);
}

const json = (body: unknown): RequestInit => ({ method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body) });

export const loadServerInfo = async (): Promise<ServerInfo> => ServerInfo.parse(await (await send("/server")).json());
export const askForCode = async (email: string): Promise<void> => void (await send("/account/code", json({ email })));
export const signIn = async (email: string, code: string): Promise<void> => void (await send("/account/session", json({ email, code })));
export const signOut = async (): Promise<void> => void (await send("/account/session", { method: "DELETE" }));
export const deleteAccount = async (): Promise<void> => void (await send("/account", { method: "DELETE" }));

/** The files of `user`. When someone else has signed in by now, in another tab, the server refuses instead of mixing them up. */
export const accountFiles = (user: string): Remote => ({
  list: async () => z.array(RemoteFile).parse(await (await send("/files", { headers: { "X-Account": user } })).json()),
  load: async (id) => {
    const response = await send(`/files/${id}`, { headers: { "X-Account": user } });
    return { version: Number(response.headers.get("X-Version")), bytes: new Uint8Array(await response.arrayBuffer()) };
  },
  save: async (id, base, bytes) => {
    if (bytes && bytes.length > MAX_SYNC_BYTES) throw new FileRefused("It is too large for your account.");
    const response = await send(`/files/${id}`, { method: bytes ? "PUT" : "DELETE", body: bytes, headers: { "Content-Type": "application/octet-stream", "X-Version": String(base), "X-Account": user } });
    return response.status === 409 ? null : z.object({ version: z.number() }).parse(await response.json()).version;
  },
});
