import { LIMITS, reportOf, SAMPLE } from "./demo/model.ts";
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
for (const start of [waitlist, () => startStage(one(".stage")), navigation, limits, differences, links, setup, conversation, name]) {
  try {
    start();
  } catch (cause) {
    console.error(cause);
  }
}

function waitlist(): void {
  for (const form of all<HTMLFormElement>("form.join")) {
    const [message, button] = [one(".join-message", form), one<HTMLButtonElement>("button", form)];
    form.addEventListener("submit", async (event) => {
      event.preventDefault();
      button.disabled = true;
      form.classList.remove("is-refused");
      const say = (text: string, ok: boolean) => {
        message.textContent = text;
        form.classList.toggle("is-joined", ok);
        form.classList.toggle("is-refused", !ok);
      };
      try {
        const response = await fetch(form.action, { method: "POST", body: new FormData(form), headers: { Accept: "application/json" } });
        const answer: unknown = await response.json();
        const text = typeof answer === "object" && answer && "message" in answer ? String(answer.message) : "That didn’t work. Try again in a moment.";
        say(response.ok ? `${text} We’ll email you when it opens.` : text, response.ok);
      } catch {
        say("We couldn’t reach the server. Check your connection and try again.", false);
      } finally {
        button.disabled = false;
      }
    });
  }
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
    slider.style.setProperty("--at", `${(slider.valueAsNumber / Number(slider.max)) * 100}%`);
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

/** Pointing at a value shows where it is on the page, and the other way round. */
function links(): void {
  const demo = one(".source-demo");
  const [note, wires] = [one(".extract-note", demo), demo.querySelector(".wires")!];
  let open = "c4";
  const draw = () => {
    const [printed, value] = [".invoice", ".extract"].map((side) => one(`${side} [data-link="${open}"]`, demo)) as [HTMLElement, HTMLElement];
    for (const cell of all("[data-link]", demo)) cell.classList.toggle("is-linked", cell === printed || cell === value);
    const quote = printed.textContent;
    note.textContent = value.classList.contains("to-check") ? `${value.textContent}: Claude was unsure about this value.` : `${value.textContent}: matches “${quote}” on page 1.`;
    wires.replaceChildren();
    const [box, page, from, table, to] = [demo, one(".invoice", demo), printed, one(".extract table", demo), value].map((element) => element.getBoundingClientRect()) as [DOMRect, DOMRect, DOMRect, DOMRect, DOMRect];
    if (table.left < page.right) return;
    // From the edge of the page to the edge of the table, so that the arrow doesn't cross out other values.
    const [x1, y1, x2, y2] = [page.right - box.left - 20, from.top - box.top + from.height / 2, table.left - box.left - 3, to.top - box.top + to.height / 2];
    wires.innerHTML = `<marker id="arrow-scan" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="8" markerHeight="8" orient="auto"><path d="M0 1 10 5 0 9z" class="arrowhead"/></marker><path d="M${x1} ${y1}L${x2} ${y2}" marker-end="url(#arrow-scan)"/><circle cx="${x1}" cy="${y1}" r="3.5"/>`;
  };
  demo.addEventListener("pointerover", ({ target }) => {
    const link = target instanceof Element ? target.closest<HTMLElement>("[data-link]")?.dataset.link : undefined;
    if (!link || link === open) return;
    open = link;
    draw();
  });
  new ResizeObserver(draw).observe(demo);
  void document.fonts.ready.then(draw);
}

function setup(): void {
  for (const copy of all(".setup .copy")) {
    copy.addEventListener("click", async () => {
      copy.textContent = await navigator.clipboard.writeText(copy.nextElementSibling!.textContent).then(
        () => "Copied",
        () => "Copy failed",
      );
      setTimeout(() => (copy.textContent = "Copy"), 1600);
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
