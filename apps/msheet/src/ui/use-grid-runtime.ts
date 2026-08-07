import {
  useCallback,
  useLayoutEffect,
  useMemo,
  useRef,
  useSyncExternalStore,
  type CSSProperties,
} from "react";
import {
  createGridRuntime,
  type GridRuntime,
  type GridRuntimeGlobalEventTargetName,
  type GridRuntimeRendererModel,
  type GridRootElementHostModel,
  type GridRuntimeSheetOverlayModel,
} from "./spreadsheet-ui-renderer";

export type SpreadsheetGridRuntime = GridRuntime<
  HTMLDivElement,
  HTMLCanvasElement,
  HTMLElement
>;

export interface GridRuntimeRootElementProps {
  "data-testid": string;
  className: string;
  ref: (root: HTMLDivElement | null) => void;
  style: CSSProperties;
  tabIndex: number;
}

export interface GridRuntimeRootElementPropsInput {
  attachRootElement: (root: HTMLDivElement | null) => void;
  host: GridRootElementHostModel;
}

export function useGridRuntime(runtimeId: number) {
  const runtime = useMemo<SpreadsheetGridRuntime>(
    () =>
      createGridRuntime<
        HTMLDivElement,
        HTMLCanvasElement,
        HTMLElement
      >({
        createCanvasSurface: createGridCanvasSurface,
        getGlobalEventTarget,
        getPixelRatio: getCanvasPixelRatio,
        getViewportFallbackSize,
        scheduleInteractionRefresh: scheduleAnimationFrame,
        scheduleScrollbarOverlayHide: scheduleGridRuntimeTimeout,
        scheduleRepaint: scheduleCanvasRepaint,
        shouldHandleRootInteractionEvent,
      }),
    [runtimeId],
  );
  const scheduledDisposeRef = useRef<{
    cancel: () => void;
    runtime: SpreadsheetGridRuntime;
  } | null>(null);
  const rootElementRef = useRef<HTMLDivElement | null>(null);
  const canvasElementRef = useRef<HTMLCanvasElement | null>(null);
  const overlayCanvasElementRef = useRef<HTMLCanvasElement | null>(null);
  const attachRootElement = useCallback(
    (root: HTMLDivElement | null) => {
      rootElementRef.current = root;
      runtime.attachRootElement(root);
    },
    [runtime],
  );
  const attachCanvasElement = useCallback(
    (canvas: HTMLCanvasElement | null) => {
      canvasElementRef.current = canvas;
      runtime.attachCanvasElement(canvas);
    },
    [runtime],
  );
  const attachOverlayCanvasElement = useCallback(
    (canvas: HTMLCanvasElement | null) => {
      overlayCanvasElementRef.current = canvas;
      runtime.attachOverlayCanvasElement(canvas);
    },
    [runtime],
  );

  useLayoutEffect(() => {
    const scheduledDispose = scheduledDisposeRef.current;
    if (scheduledDispose?.runtime === runtime) {
      scheduledDispose.cancel();
      scheduledDisposeRef.current = null;
    }

    runtime.mount({
      canvasElement: canvasElementRef.current,
      rootElement: rootElementRef.current,
    });
    runtime.attachOverlayCanvasElement(overlayCanvasElementRef.current);

    return () => {
      const timer = globalThis.setTimeout(() => {
        if (scheduledDisposeRef.current?.runtime === runtime) {
          scheduledDisposeRef.current = null;
        }
        runtime.dispose();
      }, 0);
      scheduledDisposeRef.current = {
        cancel: () => globalThis.clearTimeout(timer),
        runtime,
      };
    };
  }, [runtime]);

  return {
    attachCanvasElement,
    attachOverlayCanvasElement,
    attachRootElement,
    runtime,
  };
}

export function getGridRuntimeRootElementProps({
  attachRootElement,
  host,
}: GridRuntimeRootElementPropsInput): GridRuntimeRootElementProps {
  return {
    ref: attachRootElement,
    "data-testid": host.testId,
    className: host.className,
    style: host.style,
    tabIndex: host.tabIndex,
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

function getCanvasPixelRatio(): number {
  return globalThis.window?.devicePixelRatio || 1;
}

function createGridCanvasSurface(): HTMLCanvasElement {
  return document.createElement("canvas");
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

function scheduleAnimationFrame(callback: () => void): () => void {
  if (typeof globalThis.requestAnimationFrame !== "function") {
    return scheduleCanvasRepaint(callback);
  }

  let cancelled = false;
  const frameId = globalThis.requestAnimationFrame(() => {
    if (!cancelled) {
      callback();
    }
  });

  return () => {
    cancelled = true;
    globalThis.cancelAnimationFrame?.(frameId);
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
