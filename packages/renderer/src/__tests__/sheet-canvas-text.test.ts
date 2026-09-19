import {describe, expect, it} from "vitest";
import type {GridCanvasContext2D} from "../canvas";
import {getDisplayLines} from "../sheet-canvas-text";

const context = {measureText: (text: string) => ({width: text.length * 8})} as GridCanvasContext2D;

describe("canvas hard line breaks", () => {
  it.each(["overflow", "clip", "wrap"] as const)("preserves mixed line endings and empty lines in %s mode", wrapStyle => {
    const cache = new Map<string, string[]>();
    const lines = getDisplayLines(context, cache, "13px Arial", "first\rsecond\r\n\nlast\r", 100, wrapStyle);
    expect(lines).toEqual(["first", "second", "", "last", ""]);
    expect(getDisplayLines(context, cache, "13px Arial", "first\rsecond\r\n\nlast\r", 100, wrapStyle)).toEqual(lines);
  });
  it("wraps each hard line independently", () => {
    expect(getDisplayLines(context, new Map(), "13px Arial", "abcd\refgh", 16, "wrap")).toEqual(["ab", "cd", "ef", "gh"]);
  });
});
