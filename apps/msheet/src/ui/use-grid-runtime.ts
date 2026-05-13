import {
  useCallback,
  useLayoutEffect,
  useMemo,
  useRef,
  type RefObject,
} from "react";
import {
  createGridRuntime,
  type GridRuntime,
} from "./spreadsheet-ui-renderer";

export type SpreadsheetGridRuntime = GridRuntime<
  HTMLDivElement,
  HTMLCanvasElement,
  HTMLElement
>;

interface UseGridRuntimeInput {
  gridRef: RefObject<HTMLDivElement | null>;
}

export function useGridRuntime({
  gridRef,
}: UseGridRuntimeInput) {
  const runtime = useMemo<SpreadsheetGridRuntime>(
    () => createGridRuntime<HTMLDivElement, HTMLCanvasElement, HTMLElement>({
      getPixelRatio: getCanvasPixelRatio,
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

function getCanvasPixelRatio(): number {
  return globalThis.window?.devicePixelRatio || 1;
}
