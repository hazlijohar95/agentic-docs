import { strFromU8, strToU8, unzip, zip } from "fflate";
import { z } from "zod";
import { withKind, type SavedFile, type SavedOutput, type SavedWorkbook } from "./saved.ts";

const FORMAT = 1;
/** The same file always gives the same bytes, so that two can be compared. */
const NO_DATE = new Date(1980, 0, 1);

const list = <T>() => z.custom<T[]>((value) => Array.isArray(value));
const About = z.discriminatedUnion("kind", [
  z.object({
    format: z.literal(FORMAT),
    kind: z.literal("workbook"),
    fileName: z.string(),
    savedAt: z.number(),
    type: z.string(),
    sheet: z.string().nullable(),
    documents: z.array(z.object({ id: z.string(), name: z.string(), type: z.string() })),
    sourcedCells: list<SavedWorkbook["sourcedCells"][number]>(),
    differences: list<SavedWorkbook["differences"][number]>(),
    lost: z.array(z.string()),
  }),
  z.object({ format: z.literal(FORMAT), kind: z.enum(["document", "slides"]), fileName: z.string(), savedAt: z.number(), type: z.string(), source: z.string().nullable() }),
]);

/** One saved file with everything that belongs to it, as bytes to send. */
export async function pack(file: SavedFile): Promise<Uint8Array<ArrayBuffer>> {
  const saved = withKind(file);
  const entries: Record<string, Uint8Array> = { "about.json": strToU8(JSON.stringify(describe(saved))), file: await bytesOf(saved.file) };
  if (saved.kind === "workbook") for (const [index, { blob }] of saved.documents.entries()) entries[`documents/${index}`] = await bytesOf(blob);
  // Office files, PDFs and photos are compressed already.
  return new Promise((resolve, reject) => zip(entries, { level: 0, mtime: NO_DATE }, (error, bytes) => (error ? reject(error) : resolve(new Uint8Array(bytes)))));
}

function describe(saved: SavedFile): z.input<typeof About> {
  const { fileName, savedAt, file } = saved;
  const shared = { format: FORMAT, fileName, savedAt, type: file.type } as const;
  if (saved.kind !== "workbook") return { ...shared, kind: saved.kind, source: saved.source };
  const { kind, sheet, documents, sourcedCells, differences, lost = [] } = saved;
  return { ...shared, kind, sheet, documents: documents.map(({ id, name, blob }) => ({ id, name, type: blob.type })), sourcedCells, differences, lost };
}

/** Why one file can't be synced. The others still can. */
export class FileRefused extends Error {}

const damaged = (cause?: unknown) => new FileRefused("The copy in your account is damaged.", { cause });

export async function unpack(id: string, bytes: Uint8Array): Promise<SavedFile> {
  const entries = await new Promise<Record<string, Uint8Array>>((resolve, reject) => unzip(bytes, (error, files) => (error ? reject(damaged(error)) : resolve(files))));
  const entry = (name: string, type: string) => {
    const content = entries[name];
    if (!content) throw damaged();
    return new Blob([new Uint8Array(content)], { type });
  };
  const parsed = About.safeParse(readAbout(entries["about.json"]));
  if (!parsed.success) throw new FileRefused("A newer version of this app saved the file. Reload the page to update.");
  const { format: _, type, ...about } = parsed.data;
  const file = entry("file", type);
  if (about.kind !== "workbook") return { ...about, id, file } satisfies SavedOutput;
  const documents = about.documents.map(({ id, name, type }, index) => ({ id, name, blob: entry(`documents/${index}`, type) }));
  return { ...about, id, file, documents } satisfies SavedWorkbook;
}

function readAbout(entry: Uint8Array | undefined): unknown {
  if (!entry) throw damaged();
  try {
    return JSON.parse(strFromU8(entry));
  } catch (error) {
    throw damaged(error);
  }
}

const bytesOf = async (blob: Blob) => new Uint8Array(await blob.arrayBuffer());
