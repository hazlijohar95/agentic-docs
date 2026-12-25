const STEPS: Record<string, [number, number]> = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };

/** Makes the cells of a table one stop for the Tab key, and lets the arrow keys move between them. */
export function roving(root: HTMLElement, selector: string): void {
  const cellOf = (target: EventTarget | null) => (target instanceof Element ? target.closest<HTMLElement>(selector) : null);
  root.addEventListener("focusin", ({ target }) => {
    const cell = cellOf(target);
    cell?.closest("table")!.querySelectorAll<HTMLElement>(selector).forEach((each) => (each.tabIndex = each === cell ? 0 : -1));
  });
  root.addEventListener("keydown", (event) => {
    const [cell, step] = [cellOf(event.target), STEPS[event.key]];
    if (!cell || !step) return;
    event.preventDefault();
    const rows = [...cell.closest("table")!.rows].map((row) => [...row.querySelectorAll<HTMLElement>(selector)]).filter((cells) => cells.length);
    const at = rows.findIndex((cells) => cells.includes(cell));
    rows[at + step[0]]?.[rows[at]!.indexOf(cell) + step[1]]?.focus();
  });
}
