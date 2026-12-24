import { setFlagsFromString } from "node:v8";
import { parentPort, Worker, workerData } from "node:worker_threads";
import { type ErrorCode, OfficeError } from "./office-error.ts";

export type Run<Task, Result> = (task: Task) => Promise<Result>;
type Answer<Result> = { result: Result } | { code: ErrorCode; message: string } | { failure: string };

// `resourceLimits` below doesn't count the engine's memory, and one formula can fill the 4 GB it may otherwise take. In 64 KB pages.
setFlagsFromString("--wasm-max-mem-pages=16384");

interface Limits {
  /** How long one task may take, in milliseconds. */
  timeout: number;
  atOnce: number;
  /** How many more tasks may wait for their turn. */
  waiting: number;
}

export const OFFICE_WORKER = new URL("./office-worker.ts", import.meta.url);
export const WORKBOOK_WORKER = new URL("./workbook-worker.ts", import.meta.url);

/**
 * Runs each task in a thread of its own that ends with it. A workbook can hold formulas that take forever or fill the
 * memory, and this way they stop neither the server nor the next task, and nothing of a file stays behind.
 */
export function createRunner<Task, Result>(worker: URL, { timeout, atOnce, waiting }: Limits = { timeout: 30_000, atOnce: 2, waiting: 8 }): Run<Task, Result> {
  let running = 0;
  const queue: (() => void)[] = [];
  return async (task) => {
    if (running >= atOnce) {
      if (queue.length >= waiting) throw new OfficeError("busy", "The server is busy. Try again in a minute.");
      // The task that ends hands its place over, so `running` stays the same.
      await new Promise<void>((resolve) => queue.push(resolve));
    } else running += 1;
    try {
      return await runInThread<Task, Result>(worker, task, timeout);
    } finally {
      const next = queue.shift();
      if (next) next();
      else running -= 1;
    }
  };
}

const TOO_COMPLEX = "These files take more time or memory than this server allows.";

function runInThread<Task, Result>(file: URL, task: Task, timeout: number): Promise<Result> {
  return new Promise((resolve, reject) => {
    const worker = new Worker(file, { workerData: task, resourceLimits: { maxOldGenerationSizeMb: 1024 } });
    const end = (finish: () => void) => {
      clearTimeout(timer);
      void worker.terminate();
      finish();
    };
    const timer = setTimeout(() => end(() => reject(new OfficeError("too_complex", TOO_COMPLEX))), timeout);
    worker.on("message", (answer: Answer<Result>) =>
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

/** What a worker does: its one task, and then send the answer back. */
export async function answerTask<Task, Result>(run: Run<Task, Result>): Promise<void> {
  const task: Task = workerData;
  let answer: Answer<Result>;
  try {
    answer = { result: await run(task) };
  } catch (error) {
    // The stack without its first line, because a message can quote what is in the file.
    answer = error instanceof OfficeError ? { code: error.code, message: error.message } : { failure: error instanceof Error ? `${error.name}\n${error.stack?.split("\n").filter((line) => /^\s+at /.test(line)).join("\n")}` : "Unknown" };
  }
  parentPort?.postMessage(answer);
}
