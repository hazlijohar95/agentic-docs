export type Axis = "row" | "col";

/** Rows or columns that are added to a sheet or taken out of it. Everything counts from 0. */
export interface Structure {
  sheet: string;
  axis: Axis;
  kind: "insert" | "delete";
  at: number;
  count: number;
  /** For an insert: the row or column whose format the new ones get, by its place before the change. */
  like?: number;
}

/** How many rows and columns a sheet has. */
export const LIMIT: Record<Axis, number> = { row: 1_048_576, col: 16_384 };

/** The change that puts everything back in its place. What was deleted stays gone. */
export const reverse = (change: Structure): Structure => ({ ...change, kind: change.kind === "insert" ? "delete" : "insert" });

/** Where a row or column is afterwards, or null when it is gone. */
export function movePlace({ axis, kind, at, count }: Structure, place: number): number | null {
  if (place < at) return place;
  if (kind === "insert") return place + count < LIMIT[axis] ? place + count : null;
  return place < at + count ? null : place - count;
}

/** The same for a block with its last row or column included. It grows and shrinks with what happens inside it. */
export function moveSpan(change: Structure, first: number, last: number): [first: number, last: number] | null {
  const end = LIMIT[change.axis] - 1;
  if (first === 0 && last === end) return [first, last];
  const { kind, at, count } = change;
  if (kind === "insert") {
    const start = movePlace(change, first);
    return start === null ? null : [start, movePlace(change, last) ?? end];
  }
  const start = movePlace(change, first) ?? at;
  // What reaches the end of the sheet still does.
  const stop = last === end ? end : (movePlace(change, last) ?? at - 1);
  return start > stop || first >= at && last < at + count ? null : [start, stop];
}

/** Whether a block would be torn: something is added inside it, or only a part of it is taken out. */
export const cuts = ({ kind, at, count }: Structure, first: number, last: number): boolean =>
  kind === "insert" ? first < at && at <= last : at <= last && first < at + count && !(at <= first && last < at + count);
