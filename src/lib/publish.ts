import { initWasm } from "@extend-ai/react-xlsx";
import { jobs } from "../jobs/index.ts";
import type { Publication } from "../jobs/job.ts";
import { listFiles, loadWorkbook } from "./saved.ts";

/** What a saved workbook has to say, or null when it has no report. */
export async function publishWorkbook(id: string): Promise<{ fileName: string; publication: Publication | null }> {
  const [engine, { file, fileName }] = await Promise.all([initWasm(), loadWorkbook(id)]);
  const workbook = engine.Workbook.fromBytes(new Uint8Array(await file.arrayBuffer()));
  try {
    workbook.calculate();
    const job = jobs.find((job) => job.recognizes(workbook));
    const report = job?.report(workbook);
    return { fileName, publication: job && report ? job.publish(report) : null };
  } finally {
    workbook.free();
  }
}

export const savedWorkbooks = async () => (await listFiles()).filter(({ kind }) => kind === "workbook");
