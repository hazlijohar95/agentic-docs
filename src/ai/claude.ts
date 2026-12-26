import Anthropic from "@anthropic-ai/sdk";
import { transformJSONSchema } from "@anthropic-ai/sdk/lib/transform-json-schema";
import { z } from "zod";
import { type AskModel, type Message, ModelError, type ModelRequest, type Reply, TOO_LONG } from "./model.ts";

export const CLAUDE_MODELS = [
  { id: "claude-opus-5-6", title: "Claude Opus 5.6" },
  { id: "claude-sonnet-5-6", title: "Claude Sonnet 5.6" },
] as const;
export type ClaudeModel = (typeof CLAUDE_MODELS)[number]["id"];

interface Options {
  model?: ClaudeModel;
  /** Someone's own key, sent from their browser straight to Anthropic. Without one the SDK finds the server's credentials. */
  apiKey?: string;
}

export const claude = ({ model = CLAUDE_MODELS[0].id, apiKey }: Options = {}): AskModel => async (request) => {
  for (let attempt = 1; ; attempt += 1) {
    try {
      // The key belongs to the person at this browser, so nobody else gets to see it.
      const client = new Anthropic(apiKey === undefined ? {} : { apiKey, dangerouslyAllowBrowser: true });
      return await ask(client, model, request);
    } catch (error) {
      if (request.signal.aborted) throw error;
      if (isMalformed(error) && attempt < MOST_ATTEMPTS) continue;
      if (error instanceof ModelError) throw error;
      const message = describe(error, model, apiKey !== undefined);
      if (!message) throw error;
      throw new ModelError(message, { cause: error });
    }
  }
};

const MOST_ATTEMPTS = 3;
/** An answer that broke off or doesn't have the asked shape. Asking again can give a good one. */
class MalformedError extends ModelError {}
const isMalformed = (error: unknown) =>
  error instanceof MalformedError || (error instanceof Anthropic.AnthropicError && !(error instanceof Anthropic.APIError) && error.message.startsWith("Unable to parse tool parameter JSON"));

async function ask(client: Anthropic, model: ClaudeModel, { system, messages, tools, schema, signal, onText }: ModelRequest): Promise<Reply> {
  const stream = client.beta.messages.stream(
    {
      model,
      max_tokens: 64_000,
      betas: ["server-side-fallback-2026-07-01"],
      fallbacks: "default",
      cache_control: { type: "ephemeral" },
      system,
      output_config: { effort: "medium", ...(schema && { format: { type: "json_schema", schema: transformJSONSchema(schema.schema) } }) },
      ...(tools && { tools: tools.map(({ name, description, schema }) => ({ name, description, input_schema: { ...schema, type: "object" as const }, eager_input_streaming: true })) }),
      messages: messages.map(toClaude),
    },
    { signal },
  );
  if (onText) stream.on("text", (_delta, snapshot) => onText(snapshot));
  const { content, stop_reason: reason } = await stream.finalMessage();
  if (reason === "max_tokens" || reason === "model_context_window_exceeded") throw new ModelError(TOO_LONG);
  if (reason === "refusal") throw new ModelError("Claude declined to answer this.");
  // Any other stop can leave a call or an answer that was cut off.
  if (reason !== "end_turn" && reason !== "tool_use") throw new MalformedError("Claude did not return a usable answer. Try again.");
  const texts = content.flatMap((block) => (block.type === "text" ? [block.text] : []));
  return {
    // A fallback model can leave the first model's partial JSON before its own.
    text: schema ? (texts.at(-1) ?? "") : texts.join("\n\n"),
    calls: reason === "tool_use" ? content.flatMap((block) => (block.type === "tool_use" ? [{ id: block.id, name: block.name, input: block.input }] : [])) : [],
    raw: content,
  };
}

/** Blocks this app got from Claude and never looks into. */
const Blocks = z.custom<Anthropic.Beta.BetaContentBlockParam[]>((value) => Array.isArray(value) && value.length > 0);

function toClaude(message: Message): Anthropic.Beta.BetaMessageParam {
  if (message.role === "assistant") return { role: "assistant", content: Blocks.parse(message.reply.raw) };
  const content: Anthropic.Beta.BetaContentBlockParam[] = (message.results ?? []).map(({ id, content, failed }) => ({ type: "tool_result", tool_use_id: id, content, is_error: failed }));
  if ("file" in message) {
    const { data, mediaType } = message.file;
    content.push(
      mediaType === "application/pdf"
        ? { type: "document", source: { type: "base64", media_type: mediaType, data } }
        : { type: "image", source: { type: "base64", media_type: mediaType, data } },
    );
  }
  if (message.text) content.push({ type: "text", text: message.text });
  return { role: "user", content };
}

function describe(error: unknown, model: string, isOwnKey: boolean): string | null {
  if (error instanceof Anthropic.AuthenticationError) return isOwnKey ? "Anthropic rejected this key. Check it in the model settings." : "Anthropic rejected the server's credentials. Sign in again or check its API key.";
  if (error instanceof Anthropic.PermissionDeniedError) return `${isOwnKey ? "This key" : "The server's account"} can't use ${model}.`;
  if (error instanceof Anthropic.RateLimitError) return "Anthropic's rate limit was reached. Wait a minute and try again.";
  if (error instanceof Anthropic.APIConnectionError) return "Couldn't reach Anthropic. Check the network connection.";
  if (error instanceof Anthropic.APIError && error.status) return `Anthropic returned an error (${error.status}): ${error.message}`;
  // The SDK has no error class for missing credentials.
  if (error instanceof Anthropic.AnthropicError && error.message.startsWith("Could not resolve authentication")) {
    return "This server has no AI set up. Choose Change model to use your own, or set one up on the server: the README explains AI_BASE_URL and ANTHROPIC_API_KEY.";
  }
  if (isMalformed(error)) return "Claude did not return a usable answer. Try again.";
  return error instanceof Anthropic.AnthropicError ? `Couldn't call Claude: ${error.message}` : null;
}
