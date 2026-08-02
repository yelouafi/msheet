import { useRef, useState, type KeyboardEvent, type PointerEvent, type ReactNode } from "react";

const DEFAULT_WIDTH = 360;
const MIN_WIDTH = 300;
const MAX_WIDTH = 560;
const STORAGE_KEY = "msheet-inspector-width";

function clampWidth(width: number): number {
  return Math.max(MIN_WIDTH, Math.min(MAX_WIDTH, Math.round(width)));
}

function getInitialWidth(): number {
  if (typeof window === "undefined") return DEFAULT_WIDTH;
  const stored = Number.parseInt(window.localStorage.getItem(STORAGE_KEY) ?? "", 10);
  return Number.isFinite(stored) ? clampWidth(stored) : DEFAULT_WIDTH;
}

export function InspectorRail({
  children,
  kind,
}: {
  children: ReactNode;
  kind: "chart" | "conditionalFormat" | "pivotTable";
}) {
  const [width, setWidth] = useState(getInitialWidth);
  const widthRef = useRef(width);
  const dragRef = useRef<{ pointerId: number; startWidth: number; startX: number } | null>(null);
  widthRef.current = width;

  const persistWidth = (nextWidth: number) => {
    window.localStorage.setItem(STORAGE_KEY, String(clampWidth(nextWidth)));
  };
  const resizeBy = (delta: number) => {
    setWidth((current) => {
      const next = clampWidth(current + delta);
      persistWidth(next);
      return next;
    });
  };
  const handleKeyDown = (event: KeyboardEvent<HTMLDivElement>) => {
    if (event.key !== "ArrowLeft" && event.key !== "ArrowRight") return;
    event.preventDefault();
    resizeBy(event.key === "ArrowLeft" ? 16 : -16);
  };
  const handlePointerDown = (event: PointerEvent<HTMLDivElement>) => {
    if (event.button !== 0) return;
    event.preventDefault();
    event.currentTarget.setPointerCapture(event.pointerId);
    dragRef.current = {
      pointerId: event.pointerId,
      startWidth: width,
      startX: event.clientX,
    };
  };
  const handlePointerMove = (event: PointerEvent<HTMLDivElement>) => {
    const drag = dragRef.current;
    if (!drag || drag.pointerId !== event.pointerId) return;
    const next = clampWidth(drag.startWidth + drag.startX - event.clientX);
    widthRef.current = next;
    setWidth(next);
  };
  const finishPointerResize = (event: PointerEvent<HTMLDivElement>) => {
    const drag = dragRef.current;
    if (!drag || drag.pointerId !== event.pointerId) return;
    dragRef.current = null;
    persistWidth(widthRef.current);
    if (event.currentTarget.hasPointerCapture(event.pointerId)) {
      event.currentTarget.releasePointerCapture(event.pointerId);
    }
  };

  return (
    <div
      className="relative hidden h-full shrink-0 has-[aside]:flex"
      data-inspector-kind={kind}
      data-testid="inspector-rail"
      style={{ width }}
    >
      <div
        aria-label="Resize inspector"
        aria-orientation="vertical"
        aria-valuemax={MAX_WIDTH}
        aria-valuemin={MIN_WIDTH}
        aria-valuenow={width}
        className="absolute -left-1 top-0 z-[90] h-full w-2 cursor-col-resize touch-none outline-none after:absolute after:bottom-0 after:left-[3px] after:top-0 after:w-px after:bg-transparent hover:after:bg-blue-400 focus:after:bg-blue-500"
        role="separator"
        tabIndex={0}
        onKeyDown={handleKeyDown}
        onPointerCancel={finishPointerResize}
        onPointerDown={handlePointerDown}
        onPointerMove={handlePointerMove}
        onPointerUp={finishPointerResize}
      />
      {children}
    </div>
  );
}
