import type { CellCoord, SelectionState } from "@msheet/core/types";
import { getSelectionBounds } from "./selection/selection-model";

export interface CellBounds {
  topLeft: CellCoord;
  bottomRight: CellCoord;
}

export type AutofillDirection = "up" | "down" | "left" | "right";

export interface AutofillPlan {
  source: CellBounds;
  expanded: CellBounds;
  extension: CellBounds;
  direction: AutofillDirection;
}

export function isAutofillVertical(direction: AutofillDirection): boolean {
  return direction === "up" || direction === "down";
}

export function getAutofillPlan(
  selection: SelectionState,
  target: CellCoord,
): AutofillPlan | null {
  const source = getSelectionBounds(selection);

  const extendUp = Math.max(0, source.topLeft.row - target.row);
  const extendDown = Math.max(0, target.row - source.bottomRight.row);
  const extendLeft = Math.max(0, source.topLeft.col - target.col);
  const extendRight = Math.max(0, target.col - source.bottomRight.col);

  const verticalDistance = Math.max(extendUp, extendDown);
  const horizontalDistance = Math.max(extendLeft, extendRight);

  if (verticalDistance === 0 && horizontalDistance === 0) {
    return null;
  }

  if (verticalDistance >= horizontalDistance) {
    if (extendUp >= extendDown) {
      return {
        source,
        expanded: {
          topLeft: { row: target.row, col: source.topLeft.col },
          bottomRight: source.bottomRight,
        },
        extension: {
          topLeft: { row: target.row, col: source.topLeft.col },
          bottomRight: { row: source.topLeft.row - 1, col: source.bottomRight.col },
        },
        direction: "up",
      };
    }

    return {
      source,
      expanded: {
        topLeft: source.topLeft,
        bottomRight: { row: target.row, col: source.bottomRight.col },
      },
      extension: {
        topLeft: { row: source.bottomRight.row + 1, col: source.topLeft.col },
        bottomRight: { row: target.row, col: source.bottomRight.col },
      },
      direction: "down",
    };
  }

  if (extendLeft >= extendRight) {
    return {
      source,
      expanded: {
        topLeft: { row: source.topLeft.row, col: target.col },
        bottomRight: source.bottomRight,
      },
      extension: {
        topLeft: { row: source.topLeft.row, col: target.col },
        bottomRight: { row: source.bottomRight.row, col: source.topLeft.col - 1 },
      },
      direction: "left",
    };
  }

  return {
    source,
    expanded: {
      topLeft: source.topLeft,
      bottomRight: { row: source.bottomRight.row, col: target.col },
    },
    extension: {
      topLeft: { row: source.topLeft.row, col: source.bottomRight.col + 1 },
      bottomRight: { row: source.bottomRight.row, col: target.col },
    },
    direction: "right",
  };
}
