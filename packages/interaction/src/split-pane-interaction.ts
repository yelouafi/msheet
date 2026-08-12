export type SplitPaneAxis = "horizontal" | "vertical";

export interface SplitPaneRatioCommand {
  axis: SplitPaneAxis;
  kind: "setSplitPaneRatio";
  ratio: number | null;
}

export type SplitPaneInteractionIntent =
  | {
      axis: SplitPaneAxis;
      kind: "beginSplitPaneDrag";
      pointerId: number;
    }
  | {
      kind: "moveSplitPaneDrag";
      pointerId: number;
      ratio: number | null;
    }
  | {
      kind: "endSplitPaneDrag";
      pointerId: number;
    }
  | {
      kind: "cancelSplitPaneDrag";
      pointerId: number;
    };

export interface SplitPaneInteractionState {
  axis: SplitPaneAxis;
  pointerId: number;
}

export interface SplitPaneInteractionResult {
  command: SplitPaneRatioCommand | null;
  handled: boolean;
}

/**
 * Headless pointer-intent controller for renderer-owned split-bar geometry.
 */
export class SplitPaneInteractionController {
  private state: SplitPaneInteractionState | null = null;

  getState(): SplitPaneInteractionState | null {
    return this.state ? { ...this.state } : null;
  }

  handle(intent: SplitPaneInteractionIntent): SplitPaneInteractionResult {
    switch (intent.kind) {
      case "beginSplitPaneDrag":
        this.state = {
          axis: intent.axis,
          pointerId: intent.pointerId,
        };
        return { command: null, handled: true };
      case "moveSplitPaneDrag":
        if (!this.state || this.state.pointerId !== intent.pointerId) {
          return { command: null, handled: false };
        }
        return {
          command: {
            axis: this.state.axis,
            kind: "setSplitPaneRatio",
            ratio: normalizeRatio(intent.ratio),
          },
          handled: true,
        };
      case "endSplitPaneDrag":
      case "cancelSplitPaneDrag":
        if (!this.state || this.state.pointerId !== intent.pointerId) {
          return { command: null, handled: false };
        }
        this.state = null;
        return { command: null, handled: true };
    }
  }
}

function normalizeRatio(value: number | null): number | null {
  if (value === null || !Number.isFinite(value)) return null;
  return Math.max(0, Math.min(value, 1));
}
