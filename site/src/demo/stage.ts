import type { Publication } from "../../../src/jobs/job.ts";
import { money } from "../../../src/lib/format.ts";
import { readAmount } from "../../../src/lib/compare.ts";
import { compareFigures, type Figure, type FigureChange, type Rows } from "../../../src/office/figures.ts";
import { type Account, PERIODS, SAMPLE } from "./model.ts";
import { roving } from "./roving.ts";
import { bars, publish, slides, tableRows, variance } from "./render.ts";

type Content = Figure["content"];
type OutputName = "memo" | "slides";

const $ = <T extends Element = HTMLElement>(root: ParentNode, selector: string): T => {
  const found = root.querySelector<T>(selector);
  if (!found) throw new Error(`The page has no ${selector}.`);
  return found;
};

const calm = matchMedia("(prefers-reduced-motion: reduce)");
const ROLL = 700;
/** The variance of the operating profit, which the title of the memo and the slide give. */
const RESULT = '[data-address="F15"]';
const copy = (accounts: readonly Account[]) => accounts.map((account) => ({ ...account, amounts: [...account.amounts] }));

/** The workbook, memo and slides at the top of the page. Changing an amount makes the two files differ until they are updated. */
export function startStage(stage: HTMLElement): void {
  const [book, files, wires] = [$(stage, ".book"), $(stage, ".files"), $<SVGSVGElement>(stage, ".wires")];
  const [status, playButton, reset, address, content] = [$(book, ".stage-status"), $<HTMLButtonElement>(book, ".stage-play"), $<HTMLButtonElement>(book, ".stage-reset"), $(book, ".fx-address"), $(book, ".fx-content")];
  const [memoPage, slideHolder, result, updateButton] = [$(files, ".memo-page"), $(files, ".slide-holder"), $(files, ".files-status"), $<HTMLButtonElement>(files, ".files-update")];
  const tabOf = (name: OutputName) => $(files, `button[data-file="${name}"]`);

  /** Whether the files are beside the workbook, with room for arrows between them. */
  const isWide = () => files.offsetLeft > book.offsetLeft;

  let accounts = copy(SAMPLE);
  let publication: Publication = publish(accounts);
  let selected: HTMLElement | null = null;
  /** The amount that was changed last. It is what the outdated figures follow from, also when another cell is selected. */
  let changedCell: HTMLElement | null = null;
  let open: OutputName = "memo";

  /** What each file says for its figures, which stays as it is until someone updates the file. */
  const shown: Record<OutputName, Map<string, Content>> = { memo: new Map(), slides: new Map() };
  const keysOf = (root: ParentNode) => [...root.querySelectorAll<HTMLElement>("[data-key]")].map(({ dataset }) => dataset.key!);
  const fill = (name: OutputName, keys: string[]) => keys.forEach((key) => shown[name].set(key, publication.figures[key]!.content));
  const allSlides = document.createElement("template");
  allSlides.innerHTML = slides(publication).join("");
  fill("memo", keysOf(memoPage));
  fill("slides", keysOf(allSlides.content));

  const differences = (name: OutputName): FigureChange[] => compareFigures([...shown[name]], publication.figures);
  const roots: Record<OutputName, HTMLElement> = { memo: memoPage, slides: slideHolder };

  // The slides that aren't in front are drawn again from what the file says, never from the workbook.
  const slidesAsSaved = () => slides({ ...publication, figures: Object.fromEntries(Object.entries(publication.figures).map(([key, figure]) => [key, { ...figure, content: shown.slides.get(key) ?? figure.content }])) });

  const figuresIn = (count: number) => (count === 1 ? "1 figure" : `${count} figures`);

  function markDifferences(): Record<OutputName, number> {
    const counts = { memo: 0, slides: 0 };
    for (const name of ["memo", "slides"] as const) {
      const keys = new Set(differences(name).map(({ key }) => key));
      counts[name] = keys.size;
      for (const figure of roots[name].querySelectorAll<HTMLElement>("[data-key]")) figure.classList.toggle("is-outdated", keys.has(figure.dataset.key!));
      const badge = $(tabOf(name), ".badge");
      badge.hidden = !keys.size;
      badge.innerHTML = `<span class="sr">, </span>${keys.size}<span class="sr"> ${keys.size === 1 ? "figure differs" : "figures differ"}</span>`;
    }
    const count = counts[open];
    result.innerHTML = count ? `<strong>${figuresIn(count)} ${count === 1 ? "differs" : "differ"}</strong><span> from the workbook</span>` : "Matches the workbook";
    result.parentElement!.classList.toggle("is-open", count > 0);
    updateButton.hidden = !count;
    updateButton.textContent = `Update ${figuresIn(count)}`;
    reset.hidden = !isChanged() && !counts.memo && !counts.slides;
    return counts;
  }

  function openFile(name: OutputName): void {
    open = name;
    files.dataset.file = name;
    for (const each of ["memo", "slides"] as const) tabOf(each).setAttribute("aria-pressed", String(each === name));
    markDifferences();
    drawWires();
  }

  function changed(what: string): void {
    publication = publish(accounts);
    $(book, ".sheet-variance").outerHTML = variance(accounts);
    const count = markDifferences()[open];
    // On a narrow page the files are below the workbook, where a change to them is easy to miss.
    status.textContent = count && !isWide() ? `${what} ${figuresIn(count)} ${count === 1 ? "differs" : "differ"} below.` : what;
    drawWires(true);
  }

  /** Whether someone, or the demo itself, has changed the sample. */
  const isChanged = () => accounts.some(({ amounts }, index) => amounts.some((amount, period) => amount !== SAMPLE[index]!.amounts[period]));

  function update(name: OutputName): void {
    const changes = differences(name);
    fill(name, changes.map(({ key }) => key));
    if (name === "slides") drawThumbs();
    for (const { key, before, after } of changes) {
      if (after === null) continue;
      for (const figure of roots[name].querySelectorAll<HTMLElement>(`[data-key="${key}"]`)) show(figure, before, after);
    }
    const left = markDifferences();
    if (!left.memo && !left.slides) status.textContent = "All three files agree.";
    drawWires();
  }

  /** Writes a figure where it stands, and counts from the old amount to the new one. */
  function show(figure: HTMLElement, before: Content, after: Content): void {
    figure.classList.remove("is-fresh");
    void figure.offsetWidth;
    figure.classList.add("is-fresh");
    if (typeof after === "string") return roll(figure, typeof before === "string" ? before : "", after);
    if (figure instanceof HTMLTableElement) {
      figure.tHead?.remove();
      for (const body of [...figure.tBodies]) body.remove();
      figure.insertAdjacentHTML("beforeend", tableRows(after));
      return;
    }
    // The bars keep their places while the lengths change, then go in order.
    const lengths = [...figure.querySelectorAll<HTMLElement>("i")].map((bar) => bar.style.getPropertyValue("--w"));
    figure.innerHTML = bars(after as Rows);
    if (calm.matches) return;
    figure.querySelectorAll<HTMLElement>("i").forEach((bar, index) => {
      bar.animate([{ transform: `scaleX(${Number(lengths[index] ?? 0) / Math.max(Number(bar.style.getPropertyValue("--w")), 0.01)})` }, { transform: "none" }], { duration: ROLL, easing: "cubic-bezier(.2,.8,.2,1)" });
    });
  }

  const drawThumbs = () => {
    const drawn = slidesAsSaved();
    files.querySelectorAll<HTMLElement>(".thumb > span").forEach((thumb, index) => {
      thumb.innerHTML = drawn[index]!.replaceAll(/ data-key="\w+"/g, "");
    });
  };

  function openSlide(index: number): void {
    slideHolder.innerHTML = slidesAsSaved()[index]!;
    files.querySelectorAll(".thumb").forEach((thumb, at) => thumb.setAttribute("aria-pressed", String(at === index)));
    markDifferences();
    drawWires();
  }

  // ---- The sheet

  const input = (account: number, period: number) => book.querySelector<HTMLInputElement>(`input[data-account="${account}"][data-period="${period}"]`);
  const placeOf = ({ dataset }: HTMLInputElement) => ({ account: Number(dataset.account), period: Number(dataset.period) });
  const written = (amount: number) => (amount ? money(amount) : "-");

  function select(cell: HTMLElement): void {
    selected?.classList.remove("is-selected");
    selected = cell.closest("td");
    selected?.classList.add("is-selected");
    address.textContent = cell.dataset.address ?? "";
    content.textContent = cell instanceof HTMLInputElement ? cell.value.replaceAll(",", "") : (cell.dataset.formula ?? "");
    drawWires();
  }

  function commit(cell: HTMLInputElement): void {
    const { account, period } = placeOf(cell);
    const { label, amounts } = accounts[account]!;
    const typed = cell.value.trim();
    const amount = typed === "" || typed === "-" ? 0 : readAmount(typed);
    // Beyond this the memo's columns would no longer hold the number.
    const accepted = amount !== null && Math.abs(amount) < 1e9 ? Math.round(amount) : null;
    if (accepted === null) status.textContent = `“${typed.slice(0, 24)}” isn’t clearly an amount, so ${label} stays at ${written(amounts[period]!)}.`;
    cell.value = written(accepted ?? amounts[period]!);
    if (accepted === null || accepted === amounts[period]) return;
    amounts[period] = accepted;
    changedCell = cell.closest("td");
    changed(`${label} is now ${written(accepted)} in ${PERIODS[period]}.`);
  }

  roving(book, "[data-formula]");
  book.addEventListener("focusin", ({ target }) => {
    if (target instanceof HTMLElement && target.dataset.formula) select(target);
    if (!(target instanceof HTMLInputElement)) return;
    book.querySelectorAll("input").forEach((cell) => (cell.tabIndex = cell === target ? 0 : -1));
    select(target);
    target.select();
  });
  book.addEventListener("focusout", ({ target }) => target instanceof HTMLInputElement && commit(target));
  book.addEventListener("input", ({ target }) => {
    if (target instanceof HTMLInputElement) content.textContent = target.value;
  });
  book.addEventListener("keydown", (event) => {
    const { target, key } = event;
    if (!(target instanceof HTMLInputElement)) return;
    const { account, period } = placeOf(target);
    if (key === "Escape") {
      target.value = written(accounts[account]!.amounts[period]!);
      target.select();
      return;
    }
    const wholeCell = target.selectionStart === 0 && target.selectionEnd === target.value.length;
    const steps: Record<string, [number, number]> = { ArrowUp: [-1, 0], ArrowDown: [1, 0], Enter: [event.shiftKey ? -1 : 1, 0], ...(wholeCell && { ArrowLeft: [0, -1], ArrowRight: [0, 1] }) };
    const step = steps[key];
    if (!step) return;
    event.preventDefault();
    const next = input(account + step[0], period + step[1]);
    if (next) next.focus();
    else commit(target);
  });
  book.addEventListener("click", ({ target }) => {
    if (!(target instanceof HTMLElement)) return;
    const tab = target.closest<HTMLElement>("button[data-sheet]");
    if (tab) openSheet(tab.dataset.sheet!);
  });

  function openSheet(name: string): void {
    book.dataset.sheet = name;
    book.querySelectorAll<HTMLElement>("button[data-sheet]").forEach((tab) => tab.setAttribute("aria-pressed", String(tab.dataset.sheet === name)));
    const cell = name === "actuals" ? input(1, 2) : book.querySelector<HTMLElement>(RESULT);
    if (cell) select(cell);
  }

  // ---- The arrows, drawn as Excel draws "Trace Dependents"

  const outdatedFigures = () => [...roots[open].querySelectorAll<HTMLElement>(".fig.is-outdated")];

  /** The changed amount while there is something to update, and otherwise the selected cell. */
  function origin(): HTMLElement | null {
    if (!outdatedFigures().length) return selected;
    return book.dataset.sheet === "actuals" ? (changedCell ?? selected) : book.querySelector<HTMLElement>(RESULT);
  }

  function targets(): HTMLElement[] {
    const root = roots[open];
    const outdated = outdatedFigures();
    // With nothing to update, the arrows show where the result ends up.
    return outdated.length ? outdated : [...root.querySelectorAll<HTMLElement>('.memo span[data-key^="fig_operating"], .slide-title .fig')];
  }

  let frame = 0;
  function drawWires(animate = false): void {
    cancelAnimationFrame(frame);
    frame = requestAnimationFrame(() => {
      wires.replaceChildren();
      const start = origin();
      if (!isWide() || !start?.isConnected) return;
      const box = stage.getBoundingClientRect();
      const at = start.getBoundingClientRect();
      if (!at.width) return;
      const from = { x: at.right - box.left - 5, y: at.top - box.top + at.height / 2 };
      const drawn = new Set<string>();
      for (const target of targets()) {
        const clip = target.closest(".memo-page, .deck")!.getBoundingClientRect();
        const rect = target.getBoundingClientRect();
        const y = Math.max(rect.top, clip.top) + Math.min(rect.height, 22) / 2;
        if (y > clip.bottom - 6 || rect.bottom < clip.top + 6) continue;
        const slide = target.closest(".slide")?.getBoundingClientRect();
        // Only to what begins a line of the slide. Arrows to the rest would cross out what is on the way.
        if (slide && (rect.left - slide.left > slide.width * 0.1 || target.matches(".slide-value + p *"))) continue;
        // In the memo an arrow ends in the margin beside the line, for the same reason.
        const edge = (target.closest(".memo p")?.getBoundingClientRect().left ?? rect.left) - 6;
        const to = { x: Math.round(edge - box.left), y: Math.round(y - box.top) };
        if (drawn.has(`${to.x} ${to.y}`)) continue;
        drawn.add(`${to.x} ${to.y}`);
        const line = document.createElementNS("http://www.w3.org/2000/svg", "path");
        line.setAttribute("d", `M${from.x} ${from.y}L${to.x} ${to.y}`);
        line.setAttribute("marker-end", "url(#arrow)");
        wires.append(line);
        if (animate && !calm.matches) {
          const length = line.getTotalLength();
          line.animate([{ strokeDasharray: `0 ${length}` }, { strokeDasharray: `${length} 0` }], { duration: 520, easing: "cubic-bezier(.3,.7,.2,1)" });
        }
      }
      if (!drawn.size) return;
      const dot = document.createElementNS("http://www.w3.org/2000/svg", "circle");
      for (const [name, value] of Object.entries({ cx: from.x, cy: from.y, r: 3.5 })) dot.setAttribute(name, String(value));
      wires.append(dot);
    });
  }

  /** A button that hides itself would drop the keyboard focus, so it goes to the tab beside it. */
  function keepFocus(button: HTMLButtonElement, act: () => void, next: string): void {
    const focused = document.activeElement === button;
    act();
    if (focused && button.hidden) $(stage, next).focus({ preventScroll: true });
  }
  updateButton.addEventListener("click", () => keepFocus(updateButton, () => update(open), 'button[data-file][aria-pressed="true"]'));
  files.addEventListener("click", ({ target }) => {
    if (!(target instanceof Element)) return;
    const [thumb, tab] = [target.closest<HTMLElement>(".thumb"), target.closest<HTMLElement>("button[data-file]")];
    if (thumb) openSlide(Number(thumb.dataset.slide));
    if (tab) openFile(tab.dataset.file === "slides" ? "slides" : "memo");
  });
  function restore(): void {
    accounts = copy(SAMPLE);
    changedCell = null;
    publication = publish(accounts);
    for (const cell of book.querySelectorAll("input")) cell.value = written(accounts[placeOf(cell).account]!.amounts[placeOf(cell).period]!);
    changed("");
    update("memo");
    update("slides");
    status.textContent = "Sample figures. Change any amount.";
  }
  reset.addEventListener("click", () => keepFocus(reset, restore, 'button[data-sheet][aria-pressed="true"]'));
  new ResizeObserver(() => drawWires()).observe(stage);
  memoPage.addEventListener("scroll", () => drawWires(), { passive: true });
  void document.fonts.ready.then(() => drawWires());

  openSheet("actuals");
  markDifferences();
  status.textContent = "Sample figures. Change any amount.";
  stage.classList.add("is-live");

  // ---- One run without anyone touching it, and again when someone asks for it

  if (calm.matches) return;
  let player: AbortController | null = null;
  playButton.hidden = false;

  async function run(): Promise<void> {
    player = new AbortController();
    playButton.textContent = "Stop";
    // Nobody asked for these changes, so a screen reader doesn't read them out.
    for (const region of [status, result]) region.setAttribute("aria-live", "off");
    await play(player.signal);
    for (const region of [status, result]) region.removeAttribute("aria-live");
    playButton.textContent = "Play again";
    player = null;
  }

  const seen = new IntersectionObserver(
    ([entry]) => {
      if (!entry?.isIntersecting) return;
      seen.disconnect();
      void run();
    },
    { rootMargin: "0px 0px -45% 0px" },
  );
  seen.observe(book);
  for (const event of ["pointerdown", "keydown", "focusin"]) {
    stage.addEventListener(event, ({ target }) => {
      seen.disconnect();
      if (target !== playButton) player?.abort();
    });
  }
  playButton.addEventListener("click", () => {
    if (player) return player.abort();
    restore();
    openSheet("actuals");
    openFile("memo");
    void run();
  });

  async function play(signal: AbortSignal): Promise<void> {
    const pointer = $(stage, ".pointer");
    const wait = (time: number) =>
      new Promise<void>((resolve, reject) => {
        if (signal.aborted) return reject(signal.reason);
        const timer = setTimeout(resolve, time);
        signal.addEventListener("abort", () => (clearTimeout(timer), reject(signal.reason)), { once: true });
      });
    const moveTo = async (target: Element, shape: "cross" | "arrow") => {
      const [box, rect] = [stage.getBoundingClientRect(), target.getBoundingClientRect()];
      pointer.dataset.shape = shape;
      pointer.style.translate = `${rect.left - box.left + rect.width * 0.6}px ${rect.top - box.top + rect.height * 0.55}px`;
      await wait(900);
      pointer.animate([{ scale: 1 }, { scale: 0.8 }, { scale: 1 }], 220);
      await wait(160);
    };
    const cell = input(1, 2)!;
    try {
      await wait(900);
      pointer.classList.add("is-on");
      await moveTo(cell, "cross");
      select(cell);
      await wait(350);
      cell.value = "";
      for (const character of "96300") {
        cell.value += character;
        content.textContent = cell.value;
        await wait(130);
      }
      await wait(350);
      commit(cell);
      await wait(1900);
      // On a phone the files are further down, so their updates are left for the reader to find.
      if (!isWide()) return;
      await moveTo(updateButton, "arrow");
      update("memo");
      await wait(1200);
      await moveTo(tabOf("slides"), "arrow");
      openFile("slides");
      await wait(1200);
      await moveTo(updateButton, "arrow");
      update("slides");
    } catch {
      // Someone took over. A half-typed amount goes back to what it was.
      if (document.activeElement !== cell) cell.value = written(accounts[1]!.amounts[2]!);
      if (selected?.contains(cell)) content.textContent = cell.value.replaceAll(",", "");
    } finally {
      pointer.classList.remove("is-on");
    }
  }
}

const NUMBER = /\d[\d,]*(?:\.\d+)?/g;

/** Counts every number in a sentence to its new value. Words change straight away. */
export function roll(element: HTMLElement, before: string, after: string): void {
  const [from, to] = [before, after].map((text) => (text.match(NUMBER) ?? []).map((number) => Number(number.replaceAll(",", "")))) as [number[], number[]];
  if (calm.matches || from.length !== to.length) {
    element.textContent = after;
    return;
  }
  const decimals = (after.match(NUMBER) ?? []).map((number) => number.split(".")[1]?.length ?? 0);
  const started = performance.now();
  const step = (now: number) => {
    const progress = Math.min(1, Math.max(0, (now - started) / ROLL));
    const eased = 1 - (1 - progress) ** 4;
    let index = 0;
    element.textContent =
      progress === 1
        ? after
        : after.replace(NUMBER, () => {
            const [start, end, places] = [from[index]!, to[index]!, decimals[index]!];
            index += 1;
            return (start + (end - start) * eased).toLocaleString("en-US", { minimumFractionDigits: places, maximumFractionDigits: places });
          });
    if (progress < 1) requestAnimationFrame(step);
  };
  requestAnimationFrame(step);
}
