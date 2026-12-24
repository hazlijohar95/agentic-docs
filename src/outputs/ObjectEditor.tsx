// Adapted from the playground of react-pptx (MIT, © 2026 Extend AI): https://github.com/extend-hq/react-pptx
import type { ParsedPresentation, SlideNode } from "@extend-ai/react-pptx";
import { type CSSProperties, type RefObject, useCallback, useEffect, useRef, useState } from "react";
import { createPortal } from "react-dom";
import type { Bounds, ObjectText } from "../office/objects.ts";
import { editInPlace, type TextSession } from "./inline-text.ts";

const EMU = 914400;
/** How far an arrow key moves an object: one pixel, or ten with shift. */
const stepOf = (event: { shiftKey: boolean }) => ((event.shiftKey ? 10 : 1) * EMU) / 96;
const SMALLEST = EMU / 100;
/** The slide being worked on. The previews beside it are drawn with the same attributes. */
const STAGE = ".rpv-stage";
const SLIDE = "[data-rpv-slide-index]";
const NODE = "[data-rpv-node-path]";
const TEXT = "[data-rpv-text-content], [data-rpv-table-text-body]";
const EDGES = ["top", "right", "bottom", "left"] as const;
type Direction = -1 | 0 | 1;
const HANDLES: [Direction, Direction][] = [[-1, -1], [0, -1], [1, -1], [-1, 0], [1, 0], [-1, 1], [0, 1], [1, 1]];
const cursorOf = (x: Direction, y: Direction) => (!x ? "ns-resize" : !y ? "ew-resize" : x === y ? "nwse-resize" : "nesw-resize");
const percent = (part: number, whole: number) => `${(part / whole) * 100}%`;

interface Props {
  rootRef: RefObject<HTMLDivElement | null>;
  presentation: ParsedPresentation;
  slideIndex: number;
  busy: boolean;
  /** The index of the selected object on the slide, or null. */
  selected: number | null;
  onSelect: (index: number | null) => void;
  onMove: (node: SlideNode, bounds: Bounds) => Promise<void>;
  onText: (node: SlideNode, text: ObjectText) => void;
  onDelete: (node: SlideNode) => void;
}

/** Selecting, moving, resizing and typing on a slide that the viewer has drawn. It finds objects by the viewer's attributes. */
export function ObjectEditor({ rootRef, presentation, slideIndex, busy, selected, onSelect, onMove, onText, onDelete }: Props) {
  const [target, setTarget] = useState<HTMLElement | null>(null);
  const [preview, setPreview] = useState<Bounds | null>(null);
  const [typing, setTyping] = useState(false);
  const session = useRef<TextSession | null>(null);
  const cancelDrag = useRef<(() => void) | null>(null);
  const { size, slides } = presentation.document;
  const slide = slides[slideIndex];
  const node = selected === null ? undefined : slide?.nodes[selected];

  const select = useCallback(
    (element: HTMLElement): SlideNode | undefined => {
      const index = Number(element.dataset.rpvNodePath);
      const candidate = slide?.nodes[index];
      // An object from the layout has another source part, and changing it would change every slide.
      if (!candidate?.sourceId || candidate.sourcePart !== slide?.sourcePart) return;
      if (candidate.editing?.locks?.noSelection || candidate.editing?.kind === "contentPart" || (!candidate.editing && candidate.type !== "group")) return;
      onSelect(index);
      setTarget(element);
      element.tabIndex = -1;
      return candidate;
    },
    [slide, onSelect],
  );

  const beginDrag = useCallback(
    (event: PointerEvent, element: HTMLElement, candidate: SlideNode, handle?: { x: Direction; y: Direction }) => {
      const locks = candidate.editing?.locks;
      const surface = element.closest<HTMLElement>(SLIDE);
      if (busy || event.button !== 0 || !surface || (handle ? locks?.noResize : locks?.noMove)) return;
      session.current?.finish();
      element.focus({ preventScroll: true });
      event.preventDefault();
      const area = surface.getBoundingClientRect();
      const scale = { x: size.widthEmu / area.width, y: size.heightEmu / area.height };
      const original = candidate.transform;
      const originalStyle = element.getAttribute("style") ?? "";
      const angle = element.style.transform.includes("rotate") ? ((original.rotation ?? 0) * Math.PI) / 180 : 0;
      let next: Bounds = original;
      let moved = false;

      const resize = (dx: number, dy: number, corner: { x: Direction; y: Direction }, keepShape: boolean): Bounds => {
        const local = { x: dx * Math.cos(angle) + dy * Math.sin(angle), y: -dx * Math.sin(angle) + dy * Math.cos(angle) };
        let width = Math.max(SMALLEST, original.width + corner.x * local.x);
        let height = Math.max(SMALLEST, original.height + corner.y * local.y);
        if (locks?.noChangeAspect || (keepShape && corner.x && corner.y)) {
          const [across, down] = [width / original.width, height / original.height];
          const ratio = !corner.x ? down : !corner.y ? across : Math.max(across, down);
          width = original.width * ratio;
          height = original.height * ratio;
        }
        if (locks?.noMove) return { x: original.x, y: original.y, width, height };
        // The opposite corner stays where it is, also when the object is turned.
        const shift = { x: (corner.x * (width - original.width)) / 2, y: (corner.y * (height - original.height)) / 2 };
        return {
          x: original.x + (original.width - width) / 2 + shift.x * Math.cos(angle) - shift.y * Math.sin(angle),
          y: original.y + (original.height - height) / 2 + shift.x * Math.sin(angle) + shift.y * Math.cos(angle),
          width,
          height,
        };
      };
      const listening = new AbortController();
      const { signal } = listening;
      const restore = () => {
        if (element.isConnected) element.setAttribute("style", originalStyle);
        setPreview(null);
      };
      const stop = () => {
        listening.abort();
        cancelDrag.current = null;
      };
      const cancel = () => {
        stop();
        restore();
      };
      cancelDrag.current = cancel;
      window.addEventListener(
        "pointermove",
        (current) => {
          if (current.pointerId !== event.pointerId) return;
          const [across, down] = [current.clientX - event.clientX, current.clientY - event.clientY];
          if (!moved && Math.hypot(across, down) < 3) return;
          moved = true;
          const [dx, dy] = [across * scale.x, down * scale.y];
          const straight = current.shiftKey ? (Math.abs(dx) >= Math.abs(dy) ? "x" : "y") : null;
          next = handle
            ? resize(dx, dy, handle, current.shiftKey)
            : { ...original, x: original.x + (straight === "y" ? 0 : dx), y: original.y + (straight === "x" ? 0 : dy) };
          Object.assign(element.style, {
            left: percent(next.x, size.widthEmu),
            top: percent(next.y, size.heightEmu),
            width: percent(next.width, size.widthEmu),
            height: percent(next.height, size.heightEmu),
          });
          setPreview(next);
        },
        { signal },
      );
      window.addEventListener(
        "pointerup",
        (current) => {
          if (current.pointerId !== event.pointerId) return;
          if (!moved) return cancel();
          stop();
          // The object stays where it was dropped until the slide is drawn again.
          const { x, y, width, height } = next;
          void onMove(candidate, { x, y, width, height }).finally(restore);
        },
        { signal },
      );
      window.addEventListener("pointercancel", cancel, { signal });
      window.addEventListener("blur", cancel, { signal });
      window.addEventListener(
        "keydown",
        (current) => {
          if (current.key !== "Escape") return;
          current.preventDefault();
          current.stopImmediatePropagation();
          cancel();
        },
        { signal, capture: true },
      );
    },
    [busy, size, onMove],
  );

  const editText = useCallback(
    (body: HTMLElement) => {
      if (session.current?.body === body) return;
      session.current?.finish();
      let nodes = slide?.nodes;
      let candidate: SlideNode | undefined;
      for (const index of body.closest<HTMLElement>(NODE)?.dataset.rpvNodePath?.split(".") ?? []) {
        candidate = nodes?.[Number(index)];
        const locks = candidate?.editing?.locks;
        if (!candidate || locks?.noSelection || locks?.noTextEdit || locks?.noDrilldown) return;
        nodes = candidate.type === "group" ? candidate.children : undefined;
      }
      const found = candidate;
      if (!found?.sourceId || found.sourcePart !== slide?.sourcePart) return;
      session.current = editInPlace(
        body,
        (text) => onText(found, text),
        () => {
          session.current = null;
          setTyping(false);
        },
      );
      setTyping(true);
      body.focus({ preventScroll: true });
    },
    [slide, onText],
  );

  useEffect(() => () => session.current?.finish(false), []);
  useEffect(() => () => cancelDrag.current?.(), [presentation]);

  useEffect(() => {
    const root = rootRef.current;
    if (!root) return;
    const press = (event: PointerEvent) => {
      if (event.button !== 0 || !(event.target instanceof Element) || event.target.closest("[data-object-controls]") || !event.target.closest(STAGE)) return;
      if (session.current?.body.contains(event.target)) return;
      session.current?.finish();
      let element = event.target.closest(SLIDE) && event.target.closest<HTMLElement>(NODE);
      // Inside a group, the group is what gets selected.
      for (let outer = element; outer; outer = outer.parentElement?.closest<HTMLElement>(NODE) ?? null) element = outer;
      const candidate = element ? select(element) : undefined;
      if (!element || !candidate) return onSelect(null);
      const body = event.target.closest<HTMLElement>(TEXT);
      if (body && !candidate.editing?.locks?.noTextEdit) editText(body);
      else beginDrag(event, element, candidate);
    };
    // A click on a linked object selects it instead of leaving the app.
    const stayHere = (event: MouseEvent) => {
      if (!(event.target instanceof Element) || !event.target.closest(`${NODE} a, a${NODE}`)) return;
      event.preventDefault();
      event.stopPropagation();
    };
    root.addEventListener("pointerdown", press, true);
    root.addEventListener("click", stayHere, true);
    return () => {
      root.removeEventListener("pointerdown", press, true);
      root.removeEventListener("click", stayHere, true);
    };
  }, [rootRef, select, onSelect, beginDrag, editText]);

  // The viewer draws a slide again after every change, so the element of the selected object is a new one each time.
  useEffect(() => {
    const root = rootRef.current;
    if (!root || selected === null) return setTarget(null);
    const find = () => setTarget(root.querySelector<HTMLElement>(`${STAGE} [data-rpv-slide-index="${slideIndex}"] [data-rpv-node-path="${selected}"]`));
    find();
    const observer = new MutationObserver(find);
    observer.observe(root, { childList: true, subtree: true });
    return () => observer.disconnect();
  }, [rootRef, selected, slideIndex, presentation]);

  useEffect(() => {
    const root = rootRef.current;
    if (!root || !node || !target) return;
    const press = (event: KeyboardEvent) => {
      if (!(event.target instanceof HTMLElement) || event.target.isContentEditable || event.target.closest("[data-object-controls]")) return;
      const command = event.ctrlKey || event.metaKey || event.altKey;
      const arrow = arrowOf(event.key);
      const types = event.key.length === 1 && !command;
      if (event.key === "Escape") onSelect(null);
      else if (event.key === "Delete" || event.key === "Backspace") onDelete(node);
      else if (event.key === "Tab") {
        const elements = [...(target.closest(SLIDE)?.querySelectorAll<HTMLElement>(NODE) ?? [])].filter((element) => !element.dataset.rpvNodePath?.includes("."));
        const from = elements.indexOf(target);
        for (let offset = 1; offset <= elements.length; offset += 1) {
          const next = elements[(from + (event.shiftKey ? -offset : offset) + elements.length) % elements.length];
          if (!next || !select(next)) continue;
          next.focus({ preventScroll: true });
          break;
        }
      } else if (arrow && !command) {
        if (busy || node.editing?.locks?.noMove) return;
        const { x, y, width, height } = node.transform;
        void onMove(node, { x: x + arrow.x * stepOf(event), y: y + arrow.y * stepOf(event), width, height });
      } else if (event.key === "Enter" || event.key === "F2" || types) {
        const body = target.querySelector<HTMLElement>(TEXT);
        if (!body) return;
        editText(body);
        if (!body.isContentEditable) return;
        const range = document.createRange();
        range.selectNodeContents(body);
        // Typing replaces the text, and Enter continues at its end.
        if (!types) range.collapse(false);
        getSelection()?.removeAllRanges();
        getSelection()?.addRange(range);
        if (types) document.execCommand("insertText", false, event.key);
      } else return;
      event.preventDefault();
      event.stopPropagation();
    };
    root.addEventListener("keydown", press, true);
    return () => root.removeEventListener("keydown", press, true);
  }, [rootRef, node, target, busy, select, onSelect, onMove, onDelete, editText]);

  const surface = target?.closest<HTMLElement>(SLIDE);
  if (!node || !target || !surface) return null;
  const { x, y, width, height } = preview ?? node.transform;
  const style: CSSProperties = {
    left: percent(x, size.widthEmu),
    top: percent(y, size.heightEmu),
    // Text can make an object taller than the file says.
    width: preview ? percent(width, size.widthEmu) : target.offsetWidth,
    height: preview ? percent(height, size.heightEmu) : target.offsetHeight,
    transform: target.style.transform.replace(/scale[XY]\(-1\)/g, ""),
    borderStyle: typing ? "dashed" : "solid",
  };
  return createPortal(
    <div className="object-controls" data-object-controls style={style}>
      {EDGES.map((edge) => (
        <div
          key={edge}
          className={`object-edge is-${edge}`}
          onPointerDown={(event) => {
            event.stopPropagation();
            beginDrag(event.nativeEvent, target, node);
          }}
        />
      ))}
      {!node.editing?.locks?.noResize &&
        HANDLES.map(([x, y]) => (
          <button
            key={`${x},${y}`}
            type="button"
            className="object-handle"
            aria-label={`Resize ${[y < 0 ? "top" : y > 0 ? "bottom" : "", x < 0 ? "left" : x > 0 ? "right" : ""].filter(Boolean).join(" ")}`}
            style={{ left: `${(x + 1) * 50}%`, top: `${(y + 1) * 50}%`, cursor: cursorOf(x, y) }}
            onPointerDown={(event) => {
              event.stopPropagation();
              beginDrag(event.nativeEvent, target, node, { x, y });
            }}
            onKeyDown={(event) => {
              const arrow = arrowOf(event.key);
              if (!arrow) return;
              event.preventDefault();
              event.stopPropagation();
              const before = node.transform;
              const width = Math.max(SMALLEST, before.width + arrow.x * stepOf(event));
              const height = node.editing?.locks?.noChangeAspect ? (width * before.height) / before.width : Math.max(SMALLEST, before.height + arrow.y * stepOf(event));
              void onMove(node, { x: before.x, y: before.y, width, height });
            }}
          />
        ))}
    </div>,
    surface,
  );
}

const ARROWS: Record<string, { x: number; y: number }> = {
  ArrowLeft: { x: -1, y: 0 },
  ArrowRight: { x: 1, y: 0 },
  ArrowUp: { x: 0, y: -1 },
  ArrowDown: { x: 0, y: 1 },
};
const arrowOf = (key: string) => ARROWS[key];
