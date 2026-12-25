import { LIMITS, reportOf, SAMPLE } from "./demo/model.ts";
import { roving } from "./demo/roving.ts";
import { startStage } from "./demo/stage.ts";
import { money } from "../../src/lib/format.ts";

const all = <T extends HTMLElement>(selector: string, root: ParentNode = document) => [...root.querySelectorAll<T>(selector)];
const one = <T extends HTMLElement>(selector: string, root: ParentNode = document): T => {
  const [found] = all<T>(selector, root);
  if (!found) throw new Error(`The page has no ${selector}.`);
  return found;
};
const calm = matchMedia("(prefers-reduced-motion: reduce)");

/** Each part works on its own, so a fault in a demo never takes the waitlist with it. */
for (const start of [waitlist, shortcut, () => startStage(one(".stage")), navigation, limits, differences, links, setup, conversation, name]) {
  try {
    start();
  } catch (cause) {
    console.error(cause);
  }
}

function waitlist(): void {
  for (const form of all<HTMLFormElement>("form.join")) {
    const [message, button, field] = [one(".join-message", form), one<HTMLButtonElement>("button", form), one<HTMLInputElement>('input[type="email"]', form)];
    const label = button.textContent;
    const refuse = (text: string, isAddress = false) => {
      message.textContent = text;
      form.classList.add("is-refused");
      field.setAttribute("aria-invalid", String(isAddress));
      field.focus();
    };
    field.addEventListener("input", () => field.removeAttribute("aria-invalid"));
    form.addEventListener("submit", async (event) => {
      event.preventDefault();
      const body = new FormData(form);
      form.classList.remove("is-refused");
      message.textContent = "";
      // The button keeps its width, so that the field beside it doesn't move.
      button.style.minWidth = `${button.offsetWidth}px`;
      button.textContent = "Joining…";
      button.disabled = true;
      try {
        const response = await fetch(form.action, { method: "POST", body, headers: { Accept: "application/json" } });
        const answer: unknown = await response.json();
        const text = typeof answer === "object" && answer && "message" in answer ? String(answer.message) : "That didn’t work. Try again in a moment.";
        if (!response.ok) return refuse(text, response.status === 400 || response.status === 413);
        message.textContent = `${text} We’ll email you when the hosted version opens.`;
        // The form keeps its height, so that what is below it doesn't jump up when the field goes.
        form.style.minHeight = `${form.offsetHeight}px`;
        form.classList.add("is-joined");
      } catch {
        refuse("We couldn’t reach the server. Check your connection and try again.");
      } finally {
        button.disabled = false;
        button.textContent = label;
      }
    });
  }
}

/** The button in the menu goes to the email field, and is only there while no form is on screen. */
function shortcut(): void {
  const [button, last] = [one(".tab-join"), one("#waitlist")];
  const inView = new Set<Element>();
  const seen = new IntersectionObserver((entries) => {
    for (const { target, isIntersecting } of entries) inView[isIntersecting ? "add" : "delete"](target);
    button.classList.toggle("is-away", inView.size > 0);
  });
  for (const form of all("form.join")) seen.observe(form);
  button.addEventListener("click", (event) => {
    event.preventDefault();
    last.scrollIntoView();
    one<HTMLInputElement>('input[type="email"]', last).focus({ preventScroll: true });
  });
}

/** The tabs at the bottom show which section is being read, and how far. */
function navigation(): void {
  const strip = one(".tabs ul");
  const tabs = all<HTMLAnchorElement>(".tabs a");
  const sections = tabs.map((tab) => one(tab.hash));
  const order = sections.map((_, index) => index).sort((a, b) => sections[a]!.offsetTop - sections[b]!.offsetTop);
  let open: HTMLElement | undefined;
  const mark = () => {
    const line = innerHeight * 0.4;
    const read = order.findLast((index) => sections[index]!.getBoundingClientRect().top < line) ?? 0;
    const [tab, { top, height }] = [tabs[read]!, sections[read]!.getBoundingClientRect()];
    tab.style.setProperty("--read", String(Math.min(1, Math.max(0, (line - top) / height))));
    if (tab === open) return;
    open?.removeAttribute("aria-current");
    tab.setAttribute("aria-current", "true");
    open = tab;
    // The first tab is outside the strip, and so is the last one.
    const left = strip.contains(tab) ? tab.offsetLeft - (strip.clientWidth - tab.offsetWidth) / 2 : read ? strip.scrollWidth : 0;
    strip.scrollTo({ left, behavior: calm.matches ? "auto" : "smooth" });
  };
  addEventListener("scroll", mark, { passive: true });
  addEventListener("resize", mark);
  mark();
}

function limits(): void {
  const panel = one(".panel-compare");
  const [slider, output, count] = [one<HTMLInputElement>("input", panel), one("output", panel), one(".marked", panel)];
  const rows = all(".bar", panel);
  const draw = () => {
    const { lines } = reportOf(SAMPLE, { ...LIMITS, amount: slider.valueAsNumber });
    const marked = new Set(lines.filter(({ flagged }) => flagged).map(({ label }) => label));
    output.textContent = money(slider.valueAsNumber);
    count.textContent = String(marked.size);
    for (const row of rows) row.classList.toggle("is-marked", marked.has(one("span", row).textContent));
    slider.style.setProperty("--at", `${((slider.valueAsNumber - Number(slider.min)) / (Number(slider.max) - Number(slider.min))) * 100}%`);
  };
  slider.addEventListener("input", draw);
  draw();
}

function differences(): void {
  const panel = one(".panel-update");
  const button = one<HTMLButtonElement>(".control", panel);
  button.addEventListener("click", () => {
    const done = panel.classList.toggle("is-updated");
    button.textContent = done ? "Show it again" : "Update 1 figure";
    one(".diff-old .verdict", panel).textContent = done ? "Written. The other two were left alone." : "The memo is behind, so an update writes the new figure.";
  });
}

/** Pointing at a value, or moving to it with the keyboard, shows where it is on the page, and the other way round. */
function links(): void {
  const demo = one(".source-demo");
  const [note, wires] = [one(".extract-note", demo), demo.querySelector(".wires")!];
  const values = all(".extract td", demo);
  let open = "c4";
  const draw = () => {
    const [printed, value] = [".invoice", ".extract"].map((side) => one(`${side} [data-link="${open}"]`, demo)) as [HTMLElement, HTMLElement];
    for (const cell of all("[data-link]", demo)) cell.classList.toggle("is-linked", cell === printed || cell === value);
    const quote = printed.textContent;
    note.textContent = value.classList.contains("to-check") ? `${value.textContent}: the number differs from the document, which says ${quote}.` : `${value.textContent}: matches “${quote}” on page 1.`;
    wires.replaceChildren();
    const [box, page, from, table, to] = [demo, one(".invoice", demo), printed, one(".extract table", demo), value].map((element) => element.getBoundingClientRect()) as [DOMRect, DOMRect, DOMRect, DOMRect, DOMRect];
    if (table.left < page.right) return;
    // Along the bottom of both rows, so that the arrow gets to the value without crossing out others.
    const [x1, y1, x2, y2] = [from.right - box.left, from.bottom - box.top, to.left - box.left, to.bottom - box.top];
    wires.innerHTML = `<marker id="arrow-scan" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="8" markerHeight="8" orient="auto"><path d="M0 1 10 5 0 9z" class="arrowhead"/></marker><path d="M${x1} ${y1}L${page.right - box.left - 20} ${y1}L${table.left - box.left - 16} ${y2}L${x2} ${y2}" marker-end="url(#arrow-scan)"/><circle cx="${x1}" cy="${y1}" r="3.5"/>`;
  };
  const follow = ({ target }: Event) => {
    const link = target instanceof Element ? target.closest<HTMLElement>("[data-link]")?.dataset.link : undefined;
    if (!link || link === open) return;
    open = link;
    draw();
  };
  for (const value of values) value.tabIndex = value.dataset.link === open ? 0 : -1;
  roving(demo, ".extract td");
  demo.addEventListener("pointerover", follow);
  demo.addEventListener("focusin", follow);
  new ResizeObserver(draw).observe(demo);
  void document.fonts.ready.then(draw);
}

function setup(): void {
  for (const item of all(".setup-item")) {
    const [copy, code] = [one(".copy", item), one("pre", item)];
    const label = copy.innerHTML;
    copy.addEventListener("click", async () => {
      copy.textContent = await navigator.clipboard.writeText(code.textContent).then(
        () => "Copied",
        () => "Copy failed",
      );
      setTimeout(() => (copy.innerHTML = label), 1600);
    });
  }
}

/** Plays the conversation the first time it is on screen. Without this it is simply finished. */
function conversation(): void {
  if (calm.matches) return;
  const talk = one(".talk");
  talk.classList.add("is-waiting");
  const seen = new IntersectionObserver(
    ([entry]) => {
      if (!entry?.isIntersecting) return;
      talk.classList.remove("is-waiting");
      seen.disconnect();
    },
    { threshold: 0.35 },
  );
  seen.observe(talk);
}

/** Pointing at the name at the end of the page selects a cell of it. */
function name(): void {
  for (const sheet of document.querySelectorAll<SVGSVGElement>(".name svg")) {
    const [pick, { width, height }] = [sheet.querySelector(".name-pick")!, sheet.viewBox.baseVal];
    sheet.addEventListener("pointermove", ({ clientX, clientY }) => {
      const box = sheet.getBoundingClientRect();
      const cell = (at: number, size: number, count: number) => String(Math.min(count - 1, Math.max(0, Math.floor((at / size) * count))));
      pick.setAttribute("x", cell(clientX - box.left, box.width, width));
      pick.setAttribute("y", cell(clientY - box.top, box.height, height));
    });
  }
}
