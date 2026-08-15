import { describe, expect, it } from "vitest";
import {
  getDropdownOverlayMenuPosition,
  getPointOverlayMenuPosition,
  getSubmenuOverlayMenuPosition,
} from "../overlay-menu-position";

describe("overlay menu position", () => {
  it("clamps point-anchored menus to the viewport", () => {
    expect(getPointOverlayMenuPosition({
      fallbackSize: {
        height: 80,
        width: 120,
      },
      point: {
        x: 260,
        y: -20,
      },
      viewportSize: {
        height: 200,
        width: 320,
      },
    })).toEqual({
      left: 192,
      top: 8,
    });
  });

  it("places submenus beside the trigger and flips left near the viewport edge", () => {
    expect(getSubmenuOverlayMenuPosition({
      fallbackSize: {
        height: 100,
        width: 160,
      },
      horizontalOverlap: 6,
      triggerRect: {
        right: 310,
        top: 40,
        width: 240,
      },
      verticalOffset: 4,
      viewportSize: {
        height: 240,
        width: 360,
      },
    })).toEqual({
      left: -154,
      top: -4,
    });
  });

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
