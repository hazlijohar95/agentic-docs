// Adapted from the playground of react-pptx (MIT, © 2026 Extend AI): https://github.com/extend-hq/react-pptx
import type { ObjectText } from "../office/objects.ts";

export interface TextSession {
  body: HTMLElement;
  finish: (save?: boolean) => void;
}

function readText(node: Node): string {
  if (node.nodeType === Node.TEXT_NODE) return node.textContent ?? "";
  if (!(node instanceof HTMLElement) || node.hasAttribute("data-rpv-bullet")) return "";
  if (node.tagName === "BR") return "\n";
  return [...node.childNodes].map(readText).join("");
}

function readParagraphs(body: HTMLElement): ObjectText["paragraphs"] {
  const paragraphs: ObjectText["paragraphs"] = [];
  let loose = "";
  for (const child of body.childNodes) {
    if (!(child instanceof HTMLElement && ["DIV", "P"].includes(child.tagName))) {
      loose += readText(child);
      continue;
    }
    if (loose) paragraphs.push({ text: loose });
    loose = "";
    const source = child.dataset.rpvTextParagraph;
    // The browser ends an empty or freshly split line with a break of its own.
    const text = child.lastChild instanceof HTMLBRElement ? readText(child).slice(0, -1) : readText(child);
    paragraphs.push(source === undefined ? { text } : { text, source: Number(source) });
  }
  if (loose || !paragraphs.length) paragraphs.push({ text: loose === "\n" ? "" : loose });
  return paragraphs;
}

/** Lets someone type in a piece of slide text where it is shown. `onSave` runs only if the text changed. */
export function editInPlace(body: HTMLElement, onSave: (text: ObjectText) => void, onFinish: () => void): TextSession {
  const originalHtml = body.innerHTML;
  const originalStyle = body.getAttribute("style");
  const wordsOf = (paragraphs: ObjectText["paragraphs"]) => JSON.stringify(paragraphs.map(({ text }) => text));
  const before = wordsOf(readParagraphs(body));
  const attributes = { contenteditable: "true", role: "textbox", "aria-label": "Slide text", "aria-multiline": "true" };
  for (const [name, value] of Object.entries(attributes)) body.setAttribute(name, value);
  Object.assign(body.style, { outline: "none", cursor: "text", userSelect: "text", minHeight: "1em" });
  for (const bullet of body.querySelectorAll<HTMLElement>("[data-rpv-bullet]")) {
    bullet.contentEditable = "false";
    bullet.style.userSelect = "none";
  }

  let finished = false;
  const listening = new AbortController();
  const finish = (save = true) => {
    if (finished) return;
    finished = true;
    listening.abort();
    const paragraphs = readParagraphs(body);
    for (const name of Object.keys(attributes)) body.removeAttribute(name);
    if (originalStyle === null) body.removeAttribute("style");
    else body.setAttribute("style", originalStyle);
    if (!save) body.innerHTML = originalHtml;
    onFinish();
    if (!save || wordsOf(paragraphs) === before) return;
    const cell = body.closest<HTMLElement>("[data-rpv-cell-row]")?.dataset;
    onSave(cell ? { paragraphs, cell: { row: Number(cell.rpvCellRow), column: Number(cell.rpvCellColumn) } } : { paragraphs });
  };

  const { signal } = listening;
  body.addEventListener("blur", () => finish(), { signal });
  body.addEventListener(
    "keydown",
    (event) => {
      event.stopPropagation();
      if (event.key !== "Escape" && !(event.key === "Enter" && (event.ctrlKey || event.metaKey))) return;
      event.preventDefault();
      finish();
      body.closest<HTMLElement>("[data-rpv-node-path]")?.focus({ preventScroll: true });
    },
    { signal },
  );
  body.addEventListener(
    "paste",
    (event) => {
      event.preventDefault();
      document.execCommand("insertText", false, event.clipboardData?.getData("text/plain") ?? "");
    },
    { signal },
  );
  body.addEventListener(
    "beforeinput",
    (event) => {
      if (event.inputType.startsWith("format")) event.preventDefault();
    },
    { signal },
  );
  return { body, finish };
}
