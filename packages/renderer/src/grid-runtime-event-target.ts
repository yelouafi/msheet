export type GridRuntimeEventListener = (event: unknown) => void;

export type GridRuntimeEventListenerOptions =
  | boolean
  | {
      capture?: boolean;
      passive?: boolean;
    };

export interface GridRuntimeEventTarget {
  addEventListener: (
    type: string,
    listener: GridRuntimeEventListener,
    options?: GridRuntimeEventListenerOptions,
  ) => void;
  removeEventListener: (
    type: string,
    listener: GridRuntimeEventListener,
    options?: GridRuntimeEventListenerOptions,
  ) => void;
}

export type GridRuntimeGlobalEventTargetName = "document" | "window";

export type GridRuntimeGlobalEventTargetProvider = (
  target: GridRuntimeGlobalEventTargetName,
) => GridRuntimeEventTarget | null;
