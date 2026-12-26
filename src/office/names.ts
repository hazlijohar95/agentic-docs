import { type Cells, sameKey } from "../lib/named-figures.ts";
import { address } from "../lib/workbook.ts";
import { childOf, childrenOf, escape, insertXml, pack, readRelationships, readXml, removeNode, unpack, writeXml } from "./package.ts";

/**
 * Points a name at cells, or removes it. Only the list of names in the file changes, so a workbook made in Excel keeps
 * everything in it, also what the engine can't save.
 */
export function setName(bytes: Uint8Array, key: string, cells: Cells | null): Uint8Array {
  const parts = unpack(bytes);
  const part = readRelationships(parts, "").find(({ type }) => type.endsWith("/officeDocument"))?.target;
  if (!part) throw new Error("This isn't an Excel workbook.");
  const root = readXml(parts, part);
  // Excel can also save with the namespace of the strict standard.
  const namespace = root.namespaceURI ?? "";
  let list = childOf(root, namespace, "definedNames");
  for (const other of list ? childrenOf(list, namespace, "definedName") : []) {
    if (!other.hasAttribute("localSheetId") && sameKey(other.getAttribute("name") ?? "", key)) removeNode(other);
  }
  if (cells) {
    if (!list) {
      // Excel is strict about the order, and calls a file damaged when the names come anywhere else.
      const elements = [...root.children];
      const last = elements.findLastIndex(({ localName }) => ["sheets", "functionGroups", "externalReferences"].includes(localName ?? ""));
      list = insertXml(root, `<definedNames xmlns="${namespace}"/>`, elements[last + 1] ?? null);
    }
    const { sheet, start, end } = cells;
    const at = ({ row, col }: Cells["start"]) => address(row, col).replace(/^([A-Z]+)/, "$$$1$$");
    const target = `'${sheet.replaceAll("'", "''")}'!${at(start)}${start.row === end.row && start.col === end.col ? "" : `:${at(end)}`}`;
    insertXml(list, `<definedName xmlns="${namespace}" name="${key}">${escape(target)}</definedName>`);
  } else if (list && !list.children.length) removeNode(list);
  writeXml(parts, part, root);
  return pack(parts);
}
