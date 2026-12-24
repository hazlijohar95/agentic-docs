import { unzipSync } from "fflate";

const KINDS: [string, RegExp][] = [
  ["pivot tables", /^xl\/pivot/i],
  ["charts or drawings", /^xl\/(drawings|charts|diagrams)\/[^/]+\.xml$/i],
  ["pictures", /^xl\/media\/./i],
  ["comments", /^xl\/(.+\/)?comment[^/]*\.xml$/i],
  ["comment threads", /^xl\/threadedComments\/./i],
  ["slicers", /^xl\/(slicer|timeline)/i],
  ["macros", /vbaProject\.bin$/i],
  ["embedded objects", /^xl\/(embeddings|activeX|ctrlProps)\/./i],
  ["data connections", /^xl\/(connections\.xml|queryTables\/.)/i],
];

/**
 * Says which kinds of content a workbook loses when it is saved here, because the engine doesn't keep everything Excel
 * can put in one. `save` is only called when the file has such content. Files from before 2007 can't be checked.
 */
export function findLoss(file: Uint8Array, save: () => Uint8Array): string[] {
  if (file[0] !== 0x50 || file[1] !== 0x4b) return [];
  const before = partNames(file);
  const present = KINDS.filter(([, part]) => before.some((name) => part.test(name)));
  if (!present.length) return [];
  const after = partNames(save());
  return present.filter(([, part]) => after.filter((name) => part.test(name)).length < before.filter((name) => part.test(name)).length).map(([kind]) => kind);
}

function partNames(file: Uint8Array): string[] {
  const names: string[] = [];
  unzipSync(file, { filter: ({ name }) => (names.push(name), false) });
  return names;
}
