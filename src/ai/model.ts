import { z } from "zod";
import type { MediaType } from "../../shared/extraction.ts";

/** What the app needs from a language model. `claude.ts` and `openai.ts` each speak to one kind of service. */
export interface ModelRequest {
  /** Stays the same for a whole conversation, and so do the tools. */
  system: string;
  messages: Message[];
  tools?: ToolSpec[];
  /** Makes the answer JSON of this shape. */
  schema?: { name: string; schema: JsonSchema };
  signal: AbortSignal;
  /** The answer so far, each time it grows. */
  onText?: (text: string) => void;
}
export type AskModel = (request: ModelRequest) => Promise<Reply>;
export type JsonSchema = Record<string, unknown>;

/** The schema of what a model has to write. */
export function schemaOf(type: z.ZodType): JsonSchema {
  const { $schema: _, ...schema } = z.toJSONSchema(type);
  return schema;
}

export interface ToolSpec {
  name: string;
  description: string;
  schema: JsonSchema;
}

const ToolCall = z.object({ id: z.string(), name: z.string(), /** Not checked against the tool's schema yet. */ input: z.unknown() });
export type ToolCall = z.infer<typeof ToolCall>;

export const Reply = z.object({
  text: z.string(),
  calls: z.array(ToolCall),
  /** The answer in the service's own form. It goes back unchanged, because it can hold reasoning that only the service can read. */
  raw: z.unknown(),
});
export type Reply = z.infer<typeof Reply>;

const ToolResult = z.object({ id: z.string(), content: z.string(), failed: z.boolean() });
export type ToolResult = z.infer<typeof ToolResult>;

/** A conversation only ever grows, because services check that nothing before the last answer was changed. */
export const Message = z.discriminatedUnion("role", [
  z.object({
    role: z.literal("user"),
    /** The answers to the calls in the reply before this. */
    results: z.array(ToolResult).optional(),
    text: z.string().optional(),
  }),
  z.object({ role: z.literal("assistant"), reply: Reply }),
]);
export type Message = z.infer<typeof Message> | { role: "user"; results?: undefined; text: string; file: ModelFile };

export interface ModelFile {
  data: string;
  mediaType: MediaType;
}

export const TOO_LONG = "The answer is too long for one reply. Ask for less at a time.";

/** A failure whose message is written for the person using the app. */
export class ModelError extends Error {}

/** One line of the newline-delimited JSON that /api/assistant streams back. `text` is what was added. */
export const ReplyEvent = z.discriminatedUnion("type", [
  z.object({ type: z.literal("text"), text: z.string() }),
  z.object({ type: z.literal("done"), reply: Reply }),
  z.object({ type: z.literal("error"), message: z.string() }),
]);
export type ReplyEvent = z.infer<typeof ReplyEvent>;
