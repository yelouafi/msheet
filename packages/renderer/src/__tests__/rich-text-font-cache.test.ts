import {expect, it} from "vitest";
import {getTextWidth, getFontVerticalMetrics} from "../sheet-canvas-text";
import {CanvasRasterFake} from "./canvas-raster-fake";

it("measures the requested font after a stale context font", () => {
  const ctx = new CanvasRasterFake(11); ctx.font = "400 11px Arial";
  expect(getTextWidth(ctx, new Map(), "700 11px Arial", "Hi")).toBe(24);
  expect(getFontVerticalMetrics(ctx, new Map(), "700 22px Arial", 22)).toEqual({ascent: 20, descent: 4});
  expect(ctx.font).toBe("700 22px Arial");
});
