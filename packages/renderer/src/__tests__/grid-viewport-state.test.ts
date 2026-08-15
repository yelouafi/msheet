import { describe, expect, it } from "vitest";
import {
  createGridViewportState,
  updateGridViewportScroll,
  updateGridViewportSize,
} from "../grid-viewport-state";

describe("grid viewport state", () => {
  it("creates the initial viewport state", () => {
    expect(createGridViewportState()).toEqual({
      scrollLeft: 0,
      scrollTop: 0,
      width: 0,
      height: 0,
    });
  });

  it("keeps the same state object when scroll is unchanged", () => {
    const current = {
      scrollLeft: 12,
      scrollTop: 24,
      width: 320,
      height: 180,
    };

    expect(updateGridViewportScroll(current, {
      scrollLeft: 12,
      scrollTop: 24,
    })).toBe(current);
  });

  it("updates scroll without changing viewport size", () => {
    expect(updateGridViewportScroll({
      scrollLeft: 12,
      scrollTop: 24,
      width: 320,
      height: 180,
    }, {
      scrollLeft: 36,
      scrollTop: 48,
    })).toEqual({
      scrollLeft: 36,
      scrollTop: 48,
      width: 320,
      height: 180,
    });
  });

  it("keeps the same state object when size is unchanged", () => {
    const current = {
      scrollLeft: 12,
      scrollTop: 24,
      width: 320,
      height: 180,
    };

    expect(updateGridViewportSize(current, {
      width: 320,
      height: 180,
    })).toBe(current);
  });

  it("updates size without changing viewport scroll", () => {
    expect(updateGridViewportSize({
      scrollLeft: 12,
      scrollTop: 24,
      width: 320,
      height: 180,
    }, {
      width: 640,
      height: 360,
    })).toEqual({
      scrollLeft: 12,
      scrollTop: 24,
      width: 640,
      height: 360,
    });
  });
});
