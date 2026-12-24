import type { RenderTask } from "pdfjs-dist";
import { useEffect, useRef, useState } from "react";
import type { SourceDocument } from "./lib/document.ts";
import type { ReviewCell } from "./lib/review.ts";

/** One page of the document, with the selected cell's source marked on it. */
export function PageView({ source, page, highlight }: { source: SourceDocument; page: number; highlight: ReviewCell | null }) {
  const frame = useRef<HTMLDivElement>(null);
  const canvas = useRef<HTMLCanvasElement>(null);
  const [width, setWidth] = useState(0);
  const [size, setSize] = useState<{ width: number; height: number } | null>(null);
  const [failed, setFailed] = useState(false);

  useEffect(() => {
    const observer = new ResizeObserver(([entry]) => entry && setWidth(Math.floor(entry.contentRect.width)));
    observer.observe(frame.current!);
    return () => observer.disconnect();
  }, []);

  useEffect(() => {
    if (!width) return;
    let cancelled = false;
    let task: RenderTask | undefined;
    const draw = async () => {
      setFailed(false);
      const target = canvas.current!;
      const pixels = width * window.devicePixelRatio;
      if (source.view.kind === "image") {
        const { bitmap } = source.view;
        target.width = pixels;
        target.height = Math.round((pixels * bitmap.height) / bitmap.width);
        target.getContext("2d")!.drawImage(bitmap, 0, 0, target.width, target.height);
        setSize({ width: bitmap.width, height: bitmap.height });
        return;
      }
      const pdfPage = await source.view.pdf.getPage(page);
      if (cancelled) return;
      const natural = pdfPage.getViewport({ scale: 1 });
      const viewport = pdfPage.getViewport({ scale: pixels / natural.width });
      target.width = Math.round(viewport.width);
      target.height = Math.round(viewport.height);
      task = pdfPage.render({ canvas: target, viewport });
      setSize({ width: natural.width, height: natural.height });
      await task.promise;
    };
    draw().catch((error: unknown) => {
      if (cancelled) return;
      console.error(error);
      setFailed(true);
    });
    return () => {
      cancelled = true;
      task?.cancel();
    };
  }, [source, page, width]);

  const marked = highlight?.page === page ? highlight : null;
  const firstMark = useRef<HTMLDivElement>(null);
  useEffect(() => {
    firstMark.current?.scrollIntoView({ block: "center", inline: "nearest" });
  }, [marked, size]);

  return (
    <div className="page-frame" ref={frame}>
      <div className={marked && !marked.boxes.length ? "page page-marked" : "page"}>
        <canvas ref={canvas} role="img" aria-label={`Page ${page} of ${source.name}`} />
        {size &&
          marked?.boxes.map((box, index) => (
            <div
              key={index}
              ref={index === 0 ? firstMark : undefined}
              className="mark"
              style={{
                left: `${(box.x / size.width) * 100}%`,
                top: `${(box.y / size.height) * 100}%`,
                width: `${(box.width / size.width) * 100}%`,
                height: `${(box.height / size.height) * 100}%`,
              }}
            />
          ))}
      </div>
      {failed && <p className="notice notice-error">This page could not be displayed.</p>}
    </div>
  );
}
