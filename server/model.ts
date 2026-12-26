import { claude } from "../src/ai/claude.ts";
import type { AskModel } from "../src/ai/model.ts";
import { hostOf, openai } from "../src/ai/openai.ts";
import { refuseAddress } from "../src/ai/settings.ts";

/** The model that people use who don't bring their own, and who gets their questions. */
export interface ServerModel {
  ask: AskModel;
  recipient: string;
}

/** Any service with AI_BASE_URL and AI_MODEL, otherwise Claude. A half-filled setting stops the server, so that nothing goes to another service than was meant. */
export function readModel({ AI_BASE_URL, AI_MODEL, AI_API_KEY }: NodeJS.ProcessEnv = process.env): ServerModel {
  const [url = "", model = "", apiKey = ""] = [AI_BASE_URL, AI_MODEL, AI_API_KEY].map((value) => value?.trim());
  if (!url && !model && !apiKey) return { ask: claude(), recipient: "Anthropic" };
  const reason = refuseAddress(url) ?? (model ? null : "Enter the name of the model.");
  if (reason) throw new Error(`AI_BASE_URL and AI_MODEL are needed together. ${reason}`);
  return { ask: openai({ url, model, apiKey, isServer: true }), recipient: hostOf(url) };
}
