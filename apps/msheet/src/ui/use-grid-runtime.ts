import {
  useCallback,
  useLayoutEffect,
  useMemo,
  useRef,
  useSyncExternalStore,
  type RefObject,
} from "react";
import {
  createGridRuntime,
  type GridRuntime,
  type GridRuntimeContextMenuState,
  type GridRuntimeGlobalEventTargetName,
  type GridRuntimeRendererModel,
  type GridRuntimeResizePreview,
  type GridRuntimeSheetOverlayModel,
} from "./spreadsheet-ui-renderer";
import type {
  GridRootSurfaceMouseEvent,
  GridRootSurfacePointerEvent,
} from "./grid-root-interaction-types";

export type SpreadsheetGridRuntime = GridRuntime<
  HTMLDivElement,
  HTMLCanvasElement,
  HTMLElement,
  GridRootSurfacePointerEvent,
  GridRootSurfaceMouseEvent,
  PointerEvent,
  MouseEvent,
  MouseEvent,
  KeyboardEvent,
  ClipboardEvent
>;

interface UseGridRuntimeInput {
  gridRef: RefObject<HTMLDivElement | null>;
}

export function useGridRuntime({
  gridRef,
}: UseGridRuntimeInput) {
  const runtime = useMemo<SpreadsheetGridRuntime>(
    () =>
      createGridRuntime<
        HTMLDivElement,
        HTMLCanvasElement,
        HTMLElement,
        GridRootSurfacePointerEvent,
        GridRootSurfaceMouseEvent,
        PointerEvent,
        MouseEvent,
        MouseEvent,
        KeyboardEvent,
        ClipboardEvent
      >({
        getGlobalEventTarget,
        getPixelRatio: getCanvasPixelRatio,
        getViewportFallbackSize,
        scheduleScrollbarOverlayHide: scheduleGridRuntimeTimeout,
        scheduleRepaint: scheduleCanvasRepaint,
        shouldHandleRootInteractionEvent,
      }),
    [],
  );
  const canvasElementRef = useRef<HTMLCanvasElement | null>(null);
  const attachCanvasElement = useCallback(
    (canvas: HTMLCanvasElement | null) => {
      canvasElementRef.current = canvas;
      runtime.attachCanvasElement(canvas);
    },
    [runtime],
  );

  useLayoutEffect(() => {
    runtime.mount({
      canvasElement: canvasElementRef.current,
      rootElement: gridRef.current,
    });

    return () => {
      runtime.dispose();
    };
  }, [gridRef, runtime]);

  return {
    attachCanvasElement,
    runtime,
  };
}

export function useGridRuntimeSheetOverlayModel<
  TSheetOverlayModel extends GridRuntimeSheetOverlayModel,
>(
  runtime: SpreadsheetGridRuntime,
  fallback: TSheetOverlayModel,
): TSheetOverlayModel {
  const getSnapshot = useCallback(
    () =>
      (runtime.getSheetOverlayModel() as TSheetOverlayModel | null)
      ?? fallback,
    [
      fallback,
      runtime,
    ],
  );
  const getServerSnapshot = useCallback(
    () => fallback,
    [fallback],
  );

  return useSyncExternalStore(
    runtime.subscribeSheetOverlayModel,
    getSnapshot,
    getServerSnapshot,
  );
}

export function useGridRuntimeRendererModel<
  TRendererModel extends GridRuntimeRendererModel,
>(
  runtime: SpreadsheetGridRuntime,
  fallback: TRendererModel,
): TRendererModel {
  const getSnapshot = useCallback(
    () =>
      (runtime.getRendererModel() as TRendererModel | null)
      ?? fallback,
    [
      fallback,
      runtime,
    ],
  );
  const getServerSnapshot = useCallback(
    () => fallback,
    [fallback],
  );

  return useSyncExternalStore(
    runtime.subscribeRendererModel,
    getSnapshot,
    getServerSnapshot,
  );
}

export function useGridRuntimeResizePreview(
  runtime: SpreadsheetGridRuntime,
): GridRuntimeResizePreview | null {
  const getSnapshot = useCallback(
    () => runtime.getResizePreview(),
    [runtime],
  );
  const getServerSnapshot = useCallback(
    () => null,
    [],
  );

  return useSyncExternalStore(
    runtime.subscribeResizePreview,
    getSnapshot,
    getServerSnapshot,
  );
}

export function useGridRuntimeContextMenuState<TContextMenuKind>(
  runtime: SpreadsheetGridRuntime,
): GridRuntimeContextMenuState<TContextMenuKind> | null {
  const getSnapshot = useCallback(
    () => runtime.getContextMenuState() as
      | GridRuntimeContextMenuState<TContextMenuKind>
      | null,
    [runtime],
  );
  const getServerSnapshot = useCallback(
    () => null,
    [],
  );

  return useSyncExternalStore(
    runtime.subscribeContextMenuState,
    getSnapshot,
    getServerSnapshot,
  );
}

function getCanvasPixelRatio(): number {
  return globalThis.window?.devicePixelRatio || 1;
}

function getViewportFallbackSize() {
  return {
    height: globalThis.window?.innerHeight ?? 0,
    width: globalThis.window?.innerWidth ?? 0,
  };
}

function getGlobalEventTarget(
  target: GridRuntimeGlobalEventTargetName,
): Document | Window | null {
  if (target === "document") {
    return globalThis.document ?? null;
  }

  return globalThis.window ?? null;
}

function shouldHandleRootInteractionEvent(event: unknown): boolean {
  const target = getEventTargetElement(event);
  if (!target) return true;

  return !target.closest([
    "a[href]",
    "button",
    "input",
    "option",
    "select",
    "summary",
    "textarea",
    "[contenteditable='true']",
    "[data-menu-owned-by]",
    "[role='button']",
    "[role='menu']",
    "[role='menuitem']",
    "[role='menuitemradio']",
    "[role='option']",
  ].join(","));
}

function getEventTargetElement(event: unknown): Element | null {
  if (!event || typeof event !== "object" || !("target" in event)) {
    return null;
  }

  const target = event.target;
  if (
    target
    && typeof target === "object"
    && "closest" in target
    && typeof target.closest === "function"
  ) {
    return target as Element;
  }

  return null;
}

function scheduleCanvasRepaint(callback: () => void): () => void {
  let cancelled = false;
  const run = () => {
    if (!cancelled) {
      callback();
    }
  };

  if (typeof globalThis.queueMicrotask === "function") {
    globalThis.queueMicrotask(run);
  } else {
    Promise.resolve().then(run);
  }

  return () => {
    cancelled = true;
  };
}

function scheduleGridRuntimeTimeout(
  callback: () => void,
  delayMs: number,
): () => void {
  const timeoutId = globalThis.window?.setTimeout(callback, delayMs);
  if (timeoutId === undefined) {
    return () => undefined;
  }

  return () => {
    globalThis.window?.clearTimeout(timeoutId);
  };
}
