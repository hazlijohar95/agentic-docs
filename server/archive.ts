import { unzipSync, zipSync } from "fflate";
import type { OutputFormat } from "../src/office/refresh.ts";
import { all, type Parts, readRelationships, readXml } from "../src/office/package.ts";
import { OfficeError } from "./office-error.ts";

const MOST_PARTS = 5_000;
const MOST_UNPACKED_BYTES = 100 * 1024 * 1024;

const FORMATS = new Map<string, OutputFormat | "xlsx">([
  ["application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml", "xlsx"],
  ["application/vnd.ms-excel.sheet.macroEnabled.main+xml", "xlsx"],
  ["application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml", "docx"],
  ["application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml", "pptx"],
]);

/**
 * Unpacks an uploaded Office file within limits and packs it again without compression. The code after this then reads
 * a plain archive that can't unpack to more than what was counted here.
 */
export function openArchive(bytes: Uint8Array, name: string): { bytes: Uint8Array; format: OutputFormat | "xlsx" | null } {
  // Files from before 2007 and files with a password are not zip archives.
  if (bytes[0] !== 0x50 || bytes[1] !== 0x4b) throw new OfficeError("wrong_file_type", `The ${name} isn't an .xlsx, .docx or .pptx file. Older formats and files with a password can't be read.`);
  let [parts, packed, unpacked] = [0, 0, 0];
  const files = unzipSync(bytes, {
    filter: ({ size, originalSize }) => {
      parts += 1;
      packed += size;
      unpacked += Math.max(size, originalSize);
      // Entries that together are larger than the file share the same bytes, which only a zip bomb does.
      if (parts > MOST_PARTS || unpacked > MOST_UNPACKED_BYTES || packed > bytes.length) throw new OfficeError("too_large", `The ${name} unpacks to more than this server accepts.`);
      return true;
    },
  });
  return { bytes: zipSync(files, { level: 0 }), format: formatOf(files) };
}

/** Goes by the content of the file, because its name and the type a client sends can be anything. */
function formatOf(parts: Parts): OutputFormat | "xlsx" | null {
  const main = readRelationships(parts, "").find(({ type }) => type.endsWith("/officeDocument"))?.target;
  if (!main) return null;
  const override = all(readXml(parts, "[Content_Types].xml"), "http://schemas.openxmlformats.org/package/2006/content-types", "Override").find(
    (element) => element.getAttribute("PartName")?.toLowerCase() === `/${main}`.toLowerCase(),
  );
  return FORMATS.get(override?.getAttribute("ContentType") ?? "") ?? null;
}
