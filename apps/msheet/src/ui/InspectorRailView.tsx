import { useRef, useState, type KeyboardEvent, type PointerEvent, type ReactNode } from "react";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

const DEFAULT_WIDTH = 360;
const MIN_WIDTH = 300;
const MAX_WIDTH = 560;
const STORAGE_KEY = "msheet-inspector-width";

function clampWidth(width: number): number {
  return Math.max(MIN_WIDTH, Math.min(MAX_WIDTH, Math.round(width)));
}

function getInitialWidth(): number {
  if (typeof window === "undefined") return DEFAULT_WIDTH;
  try {
    const stored = Number.parseInt(window.localStorage.getItem(STORAGE_KEY) ?? "", 10);
    return Number.isFinite(stored) ? clampWidth(stored) : DEFAULT_WIDTH;
  } catch {
    return DEFAULT_WIDTH;
  }
}

export function InspectorRailView({
  children,
  displayLanguage,
  collapsed,
  kind,
  onCollapsedChange,
}: {
  children: ReactNode;
  displayLanguage?: DisplayLanguageSetting;
  collapsed: boolean;
  kind: "chart" | "conditionalFormat" | "pivotTable" | "slicer" | "table" | null;
  onCollapsedChange: (collapsed: boolean) => void;
}) {
  const { t } = getUiStrings(displayLanguage);
  const content = useRef<HTMLDivElement>(null);
  const [width, setWidth] = useState(getInitialWidth);
  const widthRef = useRef(width);
  const dragRef = useRef<{ pointerId: number; startWidth: number; startX: number } | null>(null);
  widthRef.current = width;

  const persistWidth = (nextWidth: number) => {
    try {
      window.localStorage.setItem(STORAGE_KEY, String(clampWidth(nextWidth)));
    } catch {
      // Inspector resizing remains available for the current session.
    }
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
    if (event.isTrusted) event.currentTarget.setPointerCapture(event.pointerId);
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

  if (collapsed && !kind) return null;
  return (
    <div
      className={collapsed ? "relative flex h-full shrink-0 border-l border-gray-300 bg-gray-50" : `relative h-full max-w-full shrink-0 ${kind ? "flex" : "hidden has-[aside]:flex"}`}
      data-inspector-kind={kind ?? undefined}
      data-testid="inspector-rail"
      style={{width: collapsed ? 36 : width}}
    >
      {collapsed ? <button type="button" className="mx-auto mt-2 flex h-7 w-7 items-center justify-center rounded-md text-[15px] text-gray-600 hover:bg-gray-200"
        aria-label={t("inspector.expand")} title={t("inspector.expand")}
        onClick={() => {onCollapsedChange(false); requestAnimationFrame(() => content.current?.querySelector<HTMLElement>('button:not(:disabled), input:not(:disabled), select:not(:disabled)')?.focus());}}>‹</button>
        : <div
          aria-label={t("inspector.resize")} aria-orientation="vertical"
          aria-valuemax={MAX_WIDTH} aria-valuemin={MIN_WIDTH} aria-valuenow={width}
          className="absolute -left-1 top-0 z-[90] h-full w-2 cursor-col-resize touch-none outline-none after:absolute after:bottom-0 after:left-[3px] after:top-0 after:w-px after:bg-transparent hover:after:bg-blue-400 focus:after:bg-blue-500"
          role="separator" tabIndex={0} onKeyDown={handleKeyDown}
          onPointerCancel={finishPointerResize} onPointerDown={handlePointerDown}
          onPointerMove={handlePointerMove} onPointerUp={finishPointerResize}
        />}
      <div ref={content} hidden={collapsed} className="relative h-full w-full">{children}</div>
    </div>
  );
}
