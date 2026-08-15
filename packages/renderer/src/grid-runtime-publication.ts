export type GridRuntimeRendererModelListener = () => void;
export type GridRuntimeSheetOverlayModelListener = () => void;

export interface GridRuntimePublication {
  dispose: () => void;
  flushRendererModelNotification: () => void;
  flushSheetOverlayModelNotification: () => void;
  notifyRendererModelListeners: () => void;
  notifySheetOverlayModelListeners: () => void;
  requestRendererModelNotification: () => void;
  requestSheetOverlayModelNotification: () => void;
  subscribeRendererModel: (
    listener: GridRuntimeRendererModelListener,
  ) => () => void;
  subscribeSheetOverlayModel: (
    listener: GridRuntimeSheetOverlayModelListener,
  ) => () => void;
}

export function createGridRuntimePublication(): GridRuntimePublication {
  const rendererModelListeners =
    new Set<GridRuntimeRendererModelListener>();
  const sheetOverlayModelListeners =
    new Set<GridRuntimeSheetOverlayModelListener>();
  let disposed = false;
  let rendererModelNotificationQueued = false;
  let sheetOverlayModelNotificationQueued = false;

  const notifyRendererModelListeners = () => {
    if (disposed) return;

    for (const listener of Array.from(rendererModelListeners)) {
      listener();
    }
  };
  const notifySheetOverlayModelListeners = () => {
    if (disposed) return;

    for (const listener of Array.from(sheetOverlayModelListeners)) {
      listener();
    }
  };

  return {
    dispose: () => {
      disposed = true;
      rendererModelListeners.clear();
      rendererModelNotificationQueued = false;
      sheetOverlayModelListeners.clear();
      sheetOverlayModelNotificationQueued = false;
    },
    flushRendererModelNotification: () => {
      if (!rendererModelNotificationQueued) return;

      rendererModelNotificationQueued = false;
      notifyRendererModelListeners();
    },
    flushSheetOverlayModelNotification: () => {
      if (!sheetOverlayModelNotificationQueued) return;

      sheetOverlayModelNotificationQueued = false;
      notifySheetOverlayModelListeners();
    },
    notifyRendererModelListeners,
    notifySheetOverlayModelListeners,
    requestRendererModelNotification: () => {
      if (
        disposed
        || rendererModelNotificationQueued
        || rendererModelListeners.size === 0
      ) {
        return;
      }

      rendererModelNotificationQueued = true;
      scheduleMicrotask(() => {
        if (!rendererModelNotificationQueued) return;
        rendererModelNotificationQueued = false;
        if (disposed) return;

        notifyRendererModelListeners();
      });
    },
    requestSheetOverlayModelNotification: () => {
      if (
        disposed
        || sheetOverlayModelNotificationQueued
        || sheetOverlayModelListeners.size === 0
      ) {
        return;
      }

      sheetOverlayModelNotificationQueued = true;
      scheduleMicrotask(() => {
        sheetOverlayModelNotificationQueued = false;
        if (disposed) return;

        notifySheetOverlayModelListeners();
      });
    },
    subscribeRendererModel: (listener) => {
      if (disposed) return () => undefined;

      rendererModelListeners.add(listener);
      return () => {
        rendererModelListeners.delete(listener);
      };
    },
    subscribeSheetOverlayModel: (listener) => {
      if (disposed) return () => undefined;

      sheetOverlayModelListeners.add(listener);
      return () => {
        sheetOverlayModelListeners.delete(listener);
      };
    },
  };
}

function scheduleMicrotask(callback: () => void): void {
  const host = globalThis as {
    queueMicrotask?: (callback: () => void) => void;
  };

  if (typeof host.queueMicrotask === "function") {
    host.queueMicrotask(callback);
    return;
  }

  Promise.resolve().then(callback);
}
