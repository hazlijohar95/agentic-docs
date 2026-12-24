import type { LinkedChange } from "../src/office/refresh.ts";
import type { OfficeResult } from "./office.ts";

export const MOST_FILE_BYTES = 20 * 1024 * 1024;

/** What Word shows for a figure that was typed over can't be told apart from the text around it, so it has no old value. */
const changeJson = ({ status, key, label, before, after }: LinkedChange) => ({ status, key, label, old: before === "" ? null : before, new: after });

/** The answer to a comparison, the same for every way of asking. */
export const comparedJson = ({ linked, changes, warnings }: OfficeResult) => ({ linked, differences: changes.map(changeJson), warnings });

/** The answer to an update: what was written, and what was left alone. */
export const updatedJson = ({ linked, changes, warnings }: OfficeResult) => ({
  linked,
  updated: changes.filter(({ status }) => status === "outdated").map(changeJson),
  kept: changes.filter(({ status }) => status !== "outdated").map(changeJson),
  warnings,
});
