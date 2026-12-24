import { setFlagsFromString } from "node:v8";
import { Worker } from "node:worker_threads";
import { type ErrorCode, OfficeError } from "./office-error.ts";
import type { OfficeResult, OfficeTask } from "./office.ts";

export type Run = (task: OfficeTask) => Promise<OfficeResult>;
export type Answer = { result: OfficeResult } | { code: ErrorCode; message: string } | { failure: string };

// `resourceLimits` below doesn't count the engine's memory, and one formula can fill the 4 GB it may otherwise take. In 64 KB pages.
setFlagsFromString("--wasm-max-mem-pages=16384");

interface Limits {
  /** How long one task may take, in milliseconds. */
  timeout: number;
  atOnce: number;
  /** How many more tasks may wait for their turn. */
  waiting: number;
}

/**
 * Runs each task in a thread of its own that ends with it. A workbook can hold formulas that take forever or fill the
 * memory, and this way they stop neither the server nor the next task, and nothing of a file stays behind.
 */
export function createRunner({ timeout, atOnce, waiting }: Limits = { timeout: 30_000, atOnce: 2, waiting: 8 }): Run {
  let running = 0;
  const queue: (() => void)[] = [];
  return async (task) => {
    if (running >= atOnce) {
      if (queue.length >= waiting) throw new OfficeError("busy", "The server is busy. Try again in a minute.");
      // The task that ends hands its place over, so `running` stays the same.
      await new Promise<void>((resolve) => queue.push(resolve));
    } else running += 1;
    try {
      return await runInThread(task, timeout);
    } finally {
      const next = queue.shift();
      if (next) next();
      else running -= 1;
    }
  };
}

const TOO_COMPLEX = "These files take more time or memory than this server allows.";

function runInThread(task: OfficeTask, timeout: number): Promise<OfficeResult> {
  return new Promise((resolve, reject) => {
    const worker = new Worker(new URL("./office-worker.ts", import.meta.url), { workerData: task, resourceLimits: { maxOldGenerationSizeMb: 1024 } });
    const end = (finish: () => void) => {
      clearTimeout(timer);
      void worker.terminate();
      finish();
    };
    const timer = setTimeout(() => end(() => reject(new OfficeError("too_complex", TOO_COMPLEX))), timeout);
    worker.on("message", (answer: Answer) =>
      end(() => {
        if ("result" in answer) resolve(answer.result);
        else if ("code" in answer) reject(new OfficeError(answer.code, answer.message));
        else reject(new Error(answer.failure));
      }),
    );
    worker.on("error", (error: NodeJS.ErrnoException) => end(() => reject(error.code === "ERR_WORKER_OUT_OF_MEMORY" ? new OfficeError("too_complex", TOO_COMPLEX) : error)));
    worker.on("exit", (code) => end(() => reject(new Error(`The worker stopped with code ${code}.`))));
  });
}
