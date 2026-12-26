import { type ParsedPresentation, parsePresentation, ReactPptxViewer, type SlideNode } from "@extend-ai/react-pptx";
import "@extend-ai/react-pptx/styles.css";
import { useCallback, useEffect, useImperativeHandle, useMemo, useRef, useState } from "react";
import { addTextBox, type Bounds, deleteObject, moveObject, type ObjectText, writeText } from "../office/objects.ts";
import { addSlide, deleteSlide, insertFigure, moveSlide } from "../office/slides.ts";
import { type EditorProps, messageOf } from "./editor.ts";
import { ObjectEditor } from "./ObjectEditor.tsx";

const MOST_STEPS = 50;
const MOST_BYTES = 64 * 1024 * 1024;

interface Shown {
  file: Uint8Array;
  presentation: ParsedPresentation;
  undo: Uint8Array[];
  redo: Uint8Array[];
}

/** Edits slides by changing the file itself and drawing it again, so what is on the screen is what gets saved. */
export default function SlidesEditor({ file, handleRef, onState, onError }: EditorProps) {
  const [shown, setShown] = useState<Shown | null>(null);
  const [slide, setSlide] = useState(0);
  const [selected, setSelected] = useState<number | null>(null);
  const [busy, setBusy] = useState(false);
  const root = useRef<HTMLDivElement>(null);
  const latest = useRef<Shown | null>(null);
  const queue = useRef(Promise.resolve());

  const show = useCallback((next: Shown) => {
    latest.current = next;
    setShown(next);
  }, []);

  useEffect(() => {
    let current = true;
    parsePresentation(file).then(
      (presentation) => current && show({ file, presentation, undo: [], redo: [] }),
      (cause: unknown) => current && onError(messageOf(cause, "The slides could not be opened.")),
    );
    return () => {
      current = false;
    };
  }, [file, onError, show]);

  /** Changes run one after the other, each on the result of the one before. */
  const step = useCallback(
    (work: (current: Shown) => Omit<Shown, "presentation"> | null): Promise<void> => {
      const run = async () => {
        const current = latest.current;
        if (!current) return;
        setBusy(true);
        try {
          const next = work(current);
          if (next) show({ ...next, presentation: await parsePresentation(next.file) });
        } catch (cause) {
          onError(messageOf(cause, "The change could not be made."));
        } finally {
          setBusy(false);
        }
      };
      queue.current = queue.current.then(run);
      return queue.current;
    },
    [onError, show],
  );
  const edit = useCallback(
    (change: (file: Uint8Array) => Uint8Array) => step(({ file, undo }) => ({ file: change(file), undo: withinLimits([...undo, file]), redo: [] })),
    [step],
  );
  const undo = useCallback(() => void step(({ file, undo, redo }) => (undo.length ? { file: undo.at(-1)!, undo: undo.slice(0, -1), redo: [...redo, file] } : null)), [step]);
  const redo = useCallback(() => void step(({ file, undo, redo }) => (redo.length ? { file: redo.at(-1)!, undo: [...undo, file], redo: redo.slice(0, -1) } : null)), [step]);

  const slides = shown?.presentation.document.slides ?? [];
  const at = Math.min(slide, Math.max(0, slides.length - 1));
  const goTo = useCallback((index: number) => {
    setSlide(index);
    setSelected(null);
  }, []);

  useImperativeHandle(
    handleRef,
    () => ({
      bytes: async () => {
        finishTyping();
        await queue.current;
        return latest.current?.file ?? file;
      },
      replace: (next) => edit(() => next),
      insert: async (key, figure) => {
        finishTyping();
        const done: { result?: ReturnType<typeof insertFigure>; cause?: unknown } = { cause: new Error("The slides are still opening.") };
        await step(({ file, presentation, undo }) => {
          const { nodes, sourcePart } = presentation.document.slides[at] ?? { nodes: [] };
          const taken = nodes.filter((node) => node.sourcePart === sourcePart).map(({ sourceId = "", transform: { x, y, width, height } }) => ({ id: sourceId, x, y, width, height }));
          try {
            done.result = insertFigure(file, at, key, figure, taken);
          } catch (cause) {
            // Whoever asked for the figure is told, not the person looking at the slides.
            done.cause = cause;
            return null;
          }
          return { file: done.result.file, undo: withinLimits([...undo, file]), redo: [] };
        });
        if (!done.result) throw done.cause;
        if (done.result.at !== at) goTo(done.result.at);
        return done.result.file;
      },
      undo,
      redo,
    }),
    [file, edit, step, undo, redo, at, goTo],
  );

  useEffect(() => {
    if (!shown) return;
    const [canUndo, canRedo] = [shown.undo.length > 0, shown.redo.length > 0];
    onState({ version: shown.file, changed: canUndo || canRedo, canUndo, canRedo });
  }, [shown, onState]);

  useEffect(() => {
    const warn = (event: BeforeUnloadEvent) => {
      if (finishTyping()) event.preventDefault();
    };
    window.addEventListener("beforeunload", warn);
    return () => window.removeEventListener("beforeunload", warn);
  }, []);

  useEffect(() => {
    // The workbook can be open beside the slides and has an undo of its own.
    let inUse = true;
    const point = (event: PointerEvent) => {
      const screen = root.current?.closest(".workspace");
      inUse = !screen || (event.target instanceof Node && screen.contains(event.target));
    };
    const press = (event: KeyboardEvent) => {
      if (!inUse) return;
      const typing = event.target instanceof HTMLElement && (event.target.isContentEditable || event.target.matches("input, textarea, select"));
      if (typing || !(event.metaKey || event.ctrlKey) || event.key.toLowerCase() !== "z") return;
      event.preventDefault();
      if (event.shiftKey) redo();
      else undo();
    };
    window.addEventListener("pointerdown", point, true);
    window.addEventListener("keydown", press);
    return () => {
      window.removeEventListener("pointerdown", point, true);
      window.removeEventListener("keydown", press);
    };
  }, [undo, redo]);

  const onMove = useCallback((node: SlideNode, bounds: Bounds) => edit((file) => moveObject(file, node, bounds)), [edit]);
  const onText = useCallback((node: SlideNode, text: ObjectText) => void edit((file) => writeText(file, node, text)), [edit]);
  const onDelete = useCallback(
    (node: SlideNode) => {
      setSelected(null);
      void edit((file) => deleteObject(file, node));
    },
    [edit],
  );
  const sourcePart = slides[at]?.sourcePart;
  const node = selected === null ? undefined : slides[at]?.nodes[selected];
  const viewportStyle = useMemo(() => ({ background: "var(--ground)" }), []);

  if (!shown) return <p className="opening">Opening the slides</p>;
  return (
    <>
      <div className="output-tools" role="toolbar" aria-label="Slides">
        <button type="button" className="button" disabled={busy} onClick={() => void edit((file) => addSlide(file, at + 1)).then(() => goTo(slides.length ? at + 1 : 0))}>
          Add slide
        </button>
        <button type="button" className="button" disabled={busy || at < 1} onClick={() => void edit((file) => moveSlide(file, at, at - 1)).then(() => goTo(at - 1))}>
          Move slide up
        </button>
        <button type="button" className="button" disabled={busy || at >= slides.length - 1} onClick={() => void edit((file) => moveSlide(file, at, at + 1)).then(() => goTo(at + 1))}>
          Move slide down
        </button>
        <button type="button" className="button" disabled={busy || slides.length < 2} onClick={() => void edit((file) => deleteSlide(file, at)).then(() => goTo(Math.max(0, at - 1)))}>
          Delete slide
        </button>
        <span className="output-tools-gap" />
        <button type="button" className="button" disabled={busy || !sourcePart} onClick={() => sourcePart && void edit((file) => addTextBox(file, sourcePart))}>
          Add text
        </button>
        <button type="button" className="button" disabled={busy || !node} onClick={() => node && onDelete(node)}>
          Delete object
        </button>
      </div>
      <div ref={root} className="output-slides">
        <ReactPptxViewer source={shown.presentation} mode="slide" slideIndex={at} onSlideChange={goTo} showThumbnails defaultZoom="fit-page" height="100%" viewportStyle={viewportStyle} />
        <ObjectEditor
          rootRef={root}
          presentation={shown.presentation}
          slideIndex={at}
          busy={busy}
          selected={selected}
          onSelect={setSelected}
          onMove={onMove}
          onText={onText}
          onDelete={onDelete}
        />
      </div>
    </>
  );
}

/** Leaving a text box puts what was typed in the file. Tells whether someone was typing. */
function finishTyping(): boolean {
  const { activeElement } = document;
  if (!(activeElement instanceof HTMLElement) || !activeElement.isContentEditable) return false;
  activeElement.blur();
  return true;
}

/** Undo keeps whole files, so large ones get fewer steps. */
function withinLimits(files: Uint8Array[]): Uint8Array[] {
  let bytes = 0;
  const kept = files.slice(-MOST_STEPS).reverse();
  const end = kept.findIndex((file, index) => (bytes += file.byteLength) > MOST_BYTES && index > 0);
  return (end < 0 ? kept : kept.slice(0, end)).reverse();
}
