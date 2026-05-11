import { describe, expect, it } from "vitest";
import { resolveGridSurfaceCursor } from "../grid-surface-cursor";

describe("grid surface cursor", () => {
  it("gives body overlay cursor priority over table selection cursor", () => {
    expect(resolveGridSurfaceCursor({
      bodyOverlayCursor: "crosshair",
      tableSelectionCursor: "cell",
    })).toBe("crosshair");
  });

  it("falls back to table selection cursor", () => {
    expect(resolveGridSurfaceCursor({
      bodyOverlayCursor: null,
      tableSelectionCursor: "cell",
    })).toBe("cell");
  });

  it("returns null when no surface cursor is active", () => {
    expect(resolveGridSurfaceCursor({
      bodyOverlayCursor: null,
      tableSelectionCursor: null,
    })).toBeNull();
  });
});
