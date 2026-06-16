export type GridRuntimeRepaintCallback = () => void;
export type GridRuntimeRepaintCancel = () => void;
export type GridRuntimeRepaintScheduler = (
  callback: GridRuntimeRepaintCallback,
) => GridRuntimeRepaintCancel;

export interface GridRuntimeRepaintController {
  cancelScheduledRepaint: () => void;
  flushScheduledRepaint: () => boolean;
  repaint: () => boolean;
  requestRepaint: () => boolean;
}

export interface GridRuntimeRepaintControllerInput {
  canRepaint: () => boolean;
  repaint: () => boolean;
  scheduleRepaint?: GridRuntimeRepaintScheduler;
}

export function createGridRuntimeRepaintController({
  canRepaint,
  repaint,
  scheduleRepaint,
}: GridRuntimeRepaintControllerInput): GridRuntimeRepaintController {
  let repaintRequested = false;
  let scheduledRepaintCancel: GridRuntimeRepaintCancel | null = null;

  const runRepaint = (): boolean => {
    if (!canRepaint()) return false;
    return repaint();
  };

  const flushScheduledRepaint = (): boolean => {
    if (scheduledRepaintCancel) {
      const cancel = scheduledRepaintCancel;
      scheduledRepaintCancel = null;
      cancel();
    }

    if (!repaintRequested) return false;
    repaintRequested = false;
    return runRepaint();
  };

  return {
    cancelScheduledRepaint: () => {
      scheduledRepaintCancel?.();
      scheduledRepaintCancel = null;
      repaintRequested = false;
    },
    flushScheduledRepaint,
    repaint: runRepaint,
    requestRepaint: () => {
      if (!canRepaint()) return false;
      repaintRequested = true;
      if (scheduledRepaintCancel) return true;

      if (!scheduleRepaint) {
        return flushScheduledRepaint();
      }

      scheduledRepaintCancel = scheduleRepaint(() => {
        scheduledRepaintCancel = null;
        flushScheduledRepaint();
      });
      return true;
    },
  };
}
