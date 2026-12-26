import { z } from "zod";

/** A file in an account. The server doesn't look inside it. */
export const RemoteFile = z.object({ id: z.string(), version: z.number(), deleted: z.boolean() });
export type RemoteFile = z.infer<typeof RemoteFile>;

/** What the app has to know about its server. */
export const ServerInfo = z.object({
  /** Who gets the questions of people without a model of their own. Null when they have to bring one. */
  recipient: z.string().nullable(),
  /** Whether people can have an account here. */
  accounts: z.boolean(),
  user: z.object({ id: z.string(), email: z.string() }).nullable(),
});
export type ServerInfo = z.infer<typeof ServerInfo>;

/** A workbook together with its documents. */
export const MAX_SYNC_BYTES = 64 * 1024 * 1024;
