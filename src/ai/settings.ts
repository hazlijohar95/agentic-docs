import { z } from "zod";

/** Which model answers. A key stays in this browser and goes only to the service it belongs to. */
export const ModelSettings = z.discriminatedUnion("use", [
  z.object({ use: z.literal("server") }),
  z.object({ use: z.literal("claude"), model: z.enum(["claude-opus-5-6", "claude-sonnet-5-6"]), apiKey: z.string().min(1) }),
  z.object({ use: z.literal("other"), url: z.string().min(1), model: z.string().min(1), apiKey: z.string() }),
]);
export type ModelSettings = z.infer<typeof ModelSettings>;

/** Services that take requests straight from a browser. */
export const SERVICES = [
  { title: "OpenAI", url: "https://api.openai.com/v1" },
  { title: "Google Gemini", url: "https://generativelanguage.googleapis.com/v1beta/openai" },
  { title: "OpenRouter", url: "https://openrouter.ai/api/v1" },
  { title: "Mistral", url: "https://api.mistral.ai/v1" },
  { title: "Groq", url: "https://api.groq.com/openai/v1" },
  { title: "DeepSeek", url: "https://api.deepseek.com/v1" },
  { title: "xAI", url: "https://api.x.ai/v1" },
  { title: "Together", url: "https://api.together.xyz/v1" },
  { title: "Ollama on this computer", url: "http://localhost:11434/v1" },
  { title: "LM Studio on this computer", url: "http://localhost:1234/v1" },
] as const;

const PLACE = "agentic-docs:model";
export const SERVER: ModelSettings = { use: "server" };

export function loadSettings(): ModelSettings {
  try {
    return ModelSettings.catch(SERVER).parse(JSON.parse(localStorage.getItem(PLACE) ?? "null"));
  } catch {
    return SERVER;
  }
}

/** Choosing the server also forgets the key. Returns false when the browser keeps nothing, so the choice lasts until the page closes. */
export function saveSettings(settings: ModelSettings): boolean {
  try {
    if (settings.use === "server") localStorage.removeItem(PLACE);
    else localStorage.setItem(PLACE, JSON.stringify(settings));
    return true;
  } catch {
    return false;
  }
}

export const forgetSettings = (): void => void saveSettings(SERVER);

/** Why these settings can't work, or null. */
export function refuseSettings(settings: ModelSettings): string | null {
  if (settings.use === "server") return null;
  if (settings.use === "claude") return settings.apiKey ? null : "Enter your Anthropic API key.";
  return refuseAddress(settings.url) ?? refuseKey(settings.url, settings.apiKey) ?? (settings.model ? null : "Enter the name of the model.");
}

export const refuseAddress = (url: string): string | null =>
  URL.canParse(url) && /^https?:$/.test(new URL(url).protocol) ? null : "Enter the full base URL, such as https://api.openai.com/v1 or http://localhost:11434/v1.";

export const isThisComputer = (url: string): boolean => URL.canParse(url) && ["localhost", "127.0.0.1", "[::1]"].includes(new URL(url).hostname);

/** Why a key can't be sent to an address from a browser, or null. */
export function refuseKey(url: string, apiKey: string): string | null {
  return apiKey && new URL(url).protocol === "http:" && !isThisComputer(url) ? "This address isn't encrypted, so others on the network could read the key. Use https." : null;
}

/**
 * Who gets what is sent, as the end of a sentence, or null when a model has to be chosen first. `server` is who the
 * server asks: null when it has no model, and undefined while that isn't known.
 */
export function recipient(settings: ModelSettings, server: string | null | undefined): string | null {
  if (settings.use === "server") return server === undefined ? "this app's server" : server && `${server}, through this app's server`;
  if (settings.use === "claude") return "Anthropic";
  return URL.canParse(settings.url) ? new URL(settings.url).host : settings.url;
}
