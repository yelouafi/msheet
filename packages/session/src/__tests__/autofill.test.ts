import { describe, expect, it } from "vitest";
import type { SelectionState } from "@msheet/core/types";
import { getAutofillPlan, isAutofillVertical } from "../autofill";

function selection(startRow: number, startCol: number, endRow: number, endCol: number): SelectionState {
  return {
    activeCell: { row: startRow, col: startCol },
    ranges: [
      {
        start: { row: startRow, col: startCol },
        end: { row: endRow, col: endCol },
      },
    ],
  };
}

describe("autofill planning", () => {
  it("does not create a plan when the drag target is inside the source selection", () => {
    expect(getAutofillPlan(selection(1, 1, 2, 2), { row: 2, col: 1 })).toBeNull();
  });

  it("plans a downward extension from the source selection", () => {
    expect(getAutofillPlan(selection(1, 1, 2, 2), { row: 5, col: 2 })).toEqual({
      source: {
        topLeft: { row: 1, col: 1 },
        bottomRight: { row: 2, col: 2 },
      },
      expanded: {
        topLeft: { row: 1, col: 1 },
        bottomRight: { row: 5, col: 2 },
      },
      extension: {
        topLeft: { row: 3, col: 1 },
        bottomRight: { row: 5, col: 2 },
      },
      direction: "down",
    });
  });

  it("plans a leftward extension when horizontal distance dominates", () => {
    expect(getAutofillPlan(selection(1, 3, 2, 4), { row: 2, col: 0 })).toEqual({
      source: {
        topLeft: { row: 1, col: 3 },
        bottomRight: { row: 2, col: 4 },
      },
      expanded: {
        topLeft: { row: 1, col: 0 },
        bottomRight: { row: 2, col: 4 },
      },
      extension: {
        topLeft: { row: 1, col: 0 },
        bottomRight: { row: 2, col: 2 },
      },
      direction: "left",
    });
  });

  it("identifies vertical directions", () => {
    expect(isAutofillVertical("up")).toBe(true);
    expect(isAutofillVertical("down")).toBe(true);
    expect(isAutofillVertical("left")).toBe(false);
    expect(isAutofillVertical("right")).toBe(false);
  });
});
