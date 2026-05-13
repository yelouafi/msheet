import type {
  ClipboardEvent as ReactClipboardEvent,
  CSSProperties,
  HTMLAttributes,
  KeyboardEvent as ReactKeyboardEvent,
  RefObject,
} from "react";
import {
  type GridRootElementHostModel,
  type GridViewportSizeSnapshot,
} from "./spreadsheet-ui-renderer";

export interface GridRootKeyboardClipboardHandlers {
  onKeyDown: (event: ReactKeyboardEvent<HTMLDivElement>) => void;
  onCopy: (event: ReactClipboardEvent<HTMLDivElement>) => void;
  onCut: (event: ReactClipboardEvent<HTMLDivElement>) => void;
  onPaste: (event: ReactClipboardEvent<HTMLDivElement>) => void;
}

export type GridRootElementProps = Pick<
  HTMLAttributes<HTMLDivElement>,
  | "onCopy"
  | "onCut"
  | "onKeyDown"
  | "onPaste"
>
  & {
    "data-testid": string;
    className: string;
    ref: RefObject<HTMLDivElement | null>;
    style: CSSProperties;
    tabIndex: number;
  };

export interface GridRootElementPropsInput {
  gridRef: RefObject<HTMLDivElement | null>;
  host: GridRootElementHostModel;
  keyboardClipboardHandlers: GridRootKeyboardClipboardHandlers;
}

export interface GridRootFocusInput {
  gridRef: RefObject<HTMLDivElement | null>;
  isEditingCell: boolean;
}

export interface GridViewportMeasurementController {
  attachResizeListener: (handler: () => void) => () => void;
  getFallbackSize: () => GridViewportSizeSnapshot;
  measureSize: () => GridViewportSizeSnapshot | null;
}

export interface GridViewportMeasurementControllerInput {
  gridRef: RefObject<HTMLElement | null>;
}

export interface GridViewportSizeHost {
  getBoundingClientRect: () => Pick<DOMRectReadOnly, "height" | "width">;
}

export function getGridRootElementProps({
  gridRef,
  host,
  keyboardClipboardHandlers,
}: GridRootElementPropsInput): GridRootElementProps {
  return {
    ref: gridRef,
    "data-testid": host.testId,
    className: host.className,
    style: host.style,
    tabIndex: host.tabIndex,
    onKeyDown: keyboardClipboardHandlers.onKeyDown,
    onCopy: keyboardClipboardHandlers.onCopy,
    onCut: keyboardClipboardHandlers.onCut,
    onPaste: keyboardClipboardHandlers.onPaste,
  };
}

export function createGridViewportMeasurementController({
  gridRef,
}: GridViewportMeasurementControllerInput): GridViewportMeasurementController {
  return {
    attachResizeListener: attachGridViewportResizeListener,
    getFallbackSize: getGridViewportFallbackSize,
    measureSize: () => getGridViewportSizeSnapshot(gridRef.current),
  };
}

export function getGridViewportSizeSnapshot(
  grid: GridViewportSizeHost | null,
): GridViewportSizeSnapshot | null {
  if (!grid) return null;

  const rect = grid.getBoundingClientRect();
  return {
    width: rect.width,
    height: rect.height,
  };
}

export function getGridViewportFallbackSize(): GridViewportSizeSnapshot {
  if (typeof window === "undefined") {
    return {
      width: 0,
      height: 0,
    };
  }

  return {
    width: window.innerWidth,
    height: window.innerHeight,
  };
}

export function attachGridViewportResizeListener(handler: () => void) {
  if (typeof window === "undefined") return () => {};

  window.addEventListener("resize", handler);
  return () => {
    window.removeEventListener("resize", handler);
  };
}

export function syncGridRootFocus({
  gridRef,
  isEditingCell,
}: GridRootFocusInput) {
  if (isEditingCell) return;
  gridRef.current?.focus();
}
