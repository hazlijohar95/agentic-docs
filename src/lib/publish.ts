import { initWasm } from "@extend-ai/react-xlsx";
import type { Publication } from "../jobs/job.ts";
import { PublishError, publishWorkbook } from "../jobs/publish.ts";
import { listFiles, loadWorkbook } from "./saved.ts";

/** What a saved workbook has to say, or null when it has no report that can be relied on. */
export async function publishSavedWorkbook(id: string): Promise<{ fileName: string; publication: Publication | null }> {
  const [engine, { file, fileName }] = await Promise.all([initWasm(), loadWorkbook(id)]);
  const bytes = new Uint8Array(await file.arrayBuffer());
  try {
    return { fileName, publication: publishWorkbook(engine, bytes, fileName).publication };
  } catch (error) {
    if (error instanceof PublishError) return { fileName, publication: null };
    throw error;
  }
}

export const savedWorkbooks = async () => (await listFiles()).filter(({ kind }) => kind === "workbook");
