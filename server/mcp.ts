import { extname } from "node:path";
import { McpServer } from "@modelcontextprotocol/server";
import { serveStdio } from "@modelcontextprotocol/server/stdio";
import { z } from "zod";
import { comparedJson, updatedJson } from "./answer.ts";
import { openFolders } from "./files.ts";
import { createRunner } from "./runner.ts";

/**
 * The same calls as the API, for an agent on this computer. It is started by the agent's app and works on files in the
 * folders it is given, because a model can't pass a whole file along. Nothing may write to stdout: that is the connection.
 */
type Folders = Awaited<ReturnType<typeof openFolders>>;

const INSTRUCTIONS = `Memos (.docx) and slides (.pptx) made here hold figures that are linked to an Excel workbook, which is the only source of the numbers.
The workbook has to be made in Agentic Docs, with its report finished. Only what is saved on disk is read, so unsaved changes in Excel, Word or PowerPoint don't count.
Never work out or retype a linked figure yourself: change the workbook, then update the file.
Tell the user about every warning, because a warning means that a number may be wrong, and about every figure an update left alone.`;

const STATUSES = `Each difference has the old value in the file, the new value in the workbook, and a status:
- outdated: an update writes the new value.
- edited: someone typed over the figure, deleted it or changed it in a way that can't be updated safely. An update leaves it alone.
- missing: the workbook no longer has the figure. An update leaves it alone.`;

const workbook = z.string().describe("Path of the Excel workbook (.xlsx or .xlsm)");
const file = z.string().describe("Path of the memo (.docx) or slides (.pptx)");
const json = (answer: object) => ({ content: [{ type: "text" as const, text: JSON.stringify(answer) }] });

function createServer(folders: Folders, run = createRunner()) {
  const server = new McpServer({ name: "agentic-docs", title: "Agentic Docs", version: "1.0.0" }, { instructions: INSTRUCTIONS });

  server.registerTool(
    "create_document",
    {
      title: "Create a memo or slides",
      description: "Makes a Word memo or PowerPoint slides from the report in a workbook, with figures that stay linked to it. Never overwrites a file.",
      inputSchema: z.object({ workbook, save_as: z.string().describe("Path of the new file. It ends in .docx for a memo or .pptx for slides.") }),
      annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
    },
    async ({ workbook, save_as }) => {
      const format = extname(save_as).slice(1).toLowerCase();
      if (format !== "docx" && format !== "pptx") throw new Error("`save_as` has to end in .docx for a memo or .pptx for slides.");
      const { file, linked, warnings } = await run({ action: "create", format, workbook: (await folders.read(workbook)).bytes });
      return json({ saved: await folders.create(save_as, file!.bytes), linked, warnings });
    },
  );

  server.registerTool(
    "compare_document",
    {
      title: "Compare with the workbook",
      description: `Lists the linked figures in a memo or slides that differ from the workbook. Changes nothing.\n${STATUSES}`,
      inputSchema: z.object({ workbook, file }),
      annotations: { readOnlyHint: true, openWorldHint: false },
    },
    async ({ workbook, file }) => {
      const [source, output] = await Promise.all([folders.read(workbook), folders.read(file)]);
      return json(comparedJson(await run({ action: "compare", workbook: source.bytes, file: output.bytes, name: file })));
    },
  );

  server.registerTool(
    "update_document",
    {
      title: "Update from the workbook",
      description: `Writes the workbook's current figures into a memo or slides, in the same file. Compare first and show the user what will change.\n${STATUSES}\nThe answer lists the figures it wrote as \`updated\` and those it left alone as \`kept\`.`,
      inputSchema: z.object({ workbook, file }),
      annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: true, openWorldHint: false },
    },
    async ({ workbook, file }) => {
      const [source, output] = await Promise.all([folders.read(workbook), folders.read(file)]);
      const result = await run({ action: "update", workbook: source.bytes, file: output.bytes, name: file });
      const answer = updatedJson(result);
      if (answer.updated.length) await folders.replace(output, result.file!.bytes);
      return json({ saved: answer.updated.length ? output.path : null, ...answer });
    },
  );

  return server;
}

try {
  const folders = await openFolders(process.argv.slice(2));
  serveStdio(() => createServer(folders));
} catch (error) {
  console.error(error instanceof Error ? error.message : error);
  console.error("Usage: node server/mcp.ts <folder> [<folder> ...]");
  process.exitCode = 1;
}
