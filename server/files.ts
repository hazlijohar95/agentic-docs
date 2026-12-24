import { randomUUID } from "node:crypto";
import { access, constants, readdir, readFile, realpath, rename, rm, stat, writeFile } from "node:fs/promises";
import { basename, dirname, isAbsolute, join, relative, resolve, sep } from "node:path";
import { MOST_FILE_BYTES } from "./answer.ts";

/** The files an agent can do something with. */
const USABLE = /\.(xlsx|xlsm|xls|csv|docx|pptx)$/i;
const MOST_LISTED = 200;

export interface OpenedFile {
  /** Where the file really is, with links followed. */
  path: string;
  bytes: Uint8Array;
  modified: number;
}

/** Reads and writes files for an agent, only inside the folders its user chose. */
export async function openFolders(names: string[]) {
  const folders = await Promise.all(names.map((name) => realpath(name)));
  const [first] = folders;
  if (!first) throw new Error("Name at least one folder to work in.");
  for (const folder of folders) if (!(await stat(folder)).isDirectory()) throw new Error(`${folder} is not a folder.`);

  /** Links are followed first, so that one can't lead out of the folders. */
  const locate = async (path: string, isNew: boolean) => {
    const full = resolve(first, path);
    const real = isNew ? join(await realpath(dirname(full)), basename(full)) : await realpath(full);
    if (!folders.some((folder) => contains(folder, real))) throw new Error(`${path} is outside the folders this server may use: ${folders.join(", ")}.`);
    return real;
  };

  return {
    folders,

    /** The usable files directly in a folder, newest first, and the folders in it. */
    async list(path: string) {
      const folder = await locate(path, false);
      const files: { path: string; modified: string }[] = [];
      const inside: string[] = [];
      for (const name of await readdir(folder)) {
        // Hidden files, and those Office keeps next to an open one.
        if (/^(\.|~\$)/.test(name)) continue;
        const full = join(folder, name);
        // A link that is broken or leads outside can't be used either.
        const found = await locate(full, false).then(stat).catch(() => null);
        if (found?.isDirectory()) inside.push(full);
        else if (found?.isFile() && USABLE.test(name)) files.push({ path: full, modified: found.mtime.toISOString() });
      }
      files.sort((a, b) => b.modified.localeCompare(a.modified));
      return { folder, files: files.slice(0, MOST_LISTED), notListed: Math.max(0, files.length - MOST_LISTED), folders: inside.sort() };
    },

    async read(path: string): Promise<OpenedFile> {
      const real = await locate(path, false);
      const { size, mtimeMs } = await stat(real);
      if (size > MOST_FILE_BYTES) throw new Error(`${path} is larger than 20 MB.`);
      return { path: real, bytes: await readFile(real), modified: mtimeMs };
    },

    /** Never overwrites a file. */
    async create(path: string, bytes: Uint8Array): Promise<string> {
      const real = await locate(path, true);
      await writeFile(real, bytes, { flag: "wx" });
      return real;
    },

    /** Swaps the whole file at once, so that a failure can't leave half of it, and only if nobody else is changing it. */
    async replace({ path, modified }: OpenedFile, bytes: Uint8Array): Promise<void> {
      await access(path, constants.W_OK);
      const [folder, name] = [dirname(path), basename(path)];
      // Office keeps such a file next to one that is open. Word drops the first letters of a longer name.
      for (const lock of [`~$${name}`, `~$${name.slice(1)}`, `~$${name.slice(2)}`]) {
        if (await exists(join(folder, lock))) throw new Error(`${name} is open in Word, Excel or PowerPoint, which would overwrite the change. Close it there and try again.`);
      }
      const { mode, mtimeMs } = await stat(path);
      if (mtimeMs !== modified) throw new Error(`${name} was changed while it was being updated, so it was left alone. Try again.`);
      const temporary = join(folder, `.${randomUUID()}.tmp`);
      try {
        await writeFile(temporary, bytes, { flag: "wx", mode });
        await rename(temporary, path);
      } finally {
        await rm(temporary, { force: true });
      }
    },
  };
}

function contains(folder: string, path: string): boolean {
  const way = relative(folder, path);
  return way !== ".." && !way.startsWith(`..${sep}`) && !isAbsolute(way);
}

const exists = (path: string) => access(path).then(() => true, () => false);
