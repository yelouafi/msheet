import { describe, expect, it } from "vitest";
import { getDropdownOverlayMenuPosition } from "../overlay-menu-position";

describe("overlay menu position", () => {
  it("places dropdowns below or above the trigger in host coordinates", () => {
    expect(getDropdownOverlayMenuPosition({
      fallbackSize: {
        height: 90,
        width: 120,
      },
      gap: 2,
      hostRect: {
        left: 20,
        top: 10,
      },
      triggerRect: {
        bottom: 190,
        right: 300,
        top: 170,
      },
      viewportSize: {
        height: 240,
        width: 360,
      },
    })).toEqual({
      left: 160,
      top: 68,
    });
  });
});
