import { parentPort, workerData } from "node:worker_threads";
import { OfficeError } from "./office-error.ts";
import { type OfficeTask, runOffice } from "./office.ts";
import type { Answer } from "./runner.ts";

const task: OfficeTask = workerData;
let answer: Answer;
try {
  answer = { result: await runOffice(task) };
} catch (error) {
  // The stack without its first line, because a message can quote what is in the file.
  answer = error instanceof OfficeError ? { code: error.code, message: error.message } : { failure: error instanceof Error ? `${error.name}\n${error.stack?.split("\n").filter((line) => /^\s+at /.test(line)).join("\n")}` : "Unknown" };
}
parentPort?.postMessage(answer);
