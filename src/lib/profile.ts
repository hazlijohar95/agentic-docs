import { z } from "zod";
import { SAMPLE_COMPANY } from "./sample.ts";

/** What stays the same from one file to the next, so that nobody types it twice. The period isn't, so it isn't kept. */
const Profile = z.object({ company: z.string(), currency: z.string() });
export type Profile = z.infer<typeof Profile>;

const PLACE = "agentic-docs:profile";
const EMPTY: Profile = { company: "", currency: "" };

export function loadProfile(): Profile {
  try {
    return Profile.catch(EMPTY).parse(JSON.parse(localStorage.getItem(PLACE) ?? "null"));
  } catch {
    return EMPTY;
  }
}

export function forgetProfile(): void {
  try {
    localStorage.removeItem(PLACE);
  } catch {
    // Nothing was kept.
  }
}

export function saveProfile({ company, currency }: Profile): void {
  if (company === SAMPLE_COMPANY) return;
  try {
    localStorage.setItem(PLACE, JSON.stringify({ company: company.trim(), currency: currency.trim() }));
  } catch {
    // Then it is asked again next time.
  }
}
