import {describe, expect, it} from "vitest";
import {placeAnchored, placeSubmenu} from "../kit/placement";

const viewport = {width: 800, height: 600};

describe("placeAnchored", () => {
  it("opens below the anchor, start-aligned, with the room below as max height", () => {
    expect(placeAnchored({anchor: {left: 100, top: 50, right: 130, bottom: 76}, size: {width: 240, height: 120}, viewport}))
      .toEqual({left: 100, top: 80, side: "bottom", maxHeight: 512});
  });

  it("flips above at the bottom edge when the content does not fit and there is more room above", () => {
    expect(placeAnchored({anchor: {left: 100, top: 500, right: 130, bottom: 526}, size: {width: 240, height: 200}, viewport}))
      .toEqual({left: 100, top: 296, side: "top", maxHeight: 488});
  });

  it("stays below and scrolls when the other side has even less room", () => {
    expect(placeAnchored({anchor: {left: 100, top: 40, right: 130, bottom: 66}, size: {width: 240, height: 200}, viewport: {width: 800, height: 200}}))
      .toEqual({left: 100, top: 70, side: "bottom", maxHeight: 122});
  });

  it("prefers the top side when asked and flips below when the top is too small", () => {
    expect(placeAnchored({anchor: {left: 100, top: 300, right: 130, bottom: 326}, size: {width: 240, height: 100}, viewport, side: "top"}))
      .toEqual({left: 100, top: 196, side: "top", maxHeight: 288});
    expect(placeAnchored({anchor: {left: 100, top: 30, right: 130, bottom: 56}, size: {width: 240, height: 100}, viewport, side: "top"}))
      .toEqual({left: 100, top: 60, side: "bottom", maxHeight: 532});
  });

  it("clamps horizontally at the right edge and for end alignment past the left edge", () => {
    expect(placeAnchored({anchor: {left: 700, top: 50, right: 730, bottom: 76}, size: {width: 240, height: 120}, viewport}).left).toBe(552);
    expect(placeAnchored({anchor: {left: 400, top: 50, right: 430, bottom: 76}, size: {width: 240, height: 120}, viewport, align: "end"}).left).toBe(190);
    expect(placeAnchored({anchor: {left: 100, top: 50, right: 130, bottom: 76}, size: {width: 240, height: 120}, viewport, align: "end"}).left).toBe(8);
  });

  it("keeps the asked side without flipping when flip is false, with that side's room as max height", () => {
    expect(placeAnchored({anchor: {left: 100, top: 500, right: 130, bottom: 526}, size: {width: 240, height: 200}, viewport, flip: false}))
      .toEqual({left: 100, top: 530, side: "bottom", maxHeight: 62});
  });

  it("places at a point (a zero-size anchor), flipping and clamping into the viewport", () => {
    expect(placeAnchored({anchor: {left: 260, top: 150, right: 260, bottom: 150}, size: {width: 120, height: 80}, viewport: {width: 320, height: 200}, gap: 0}))
      .toEqual({left: 192, top: 70, side: "top", maxHeight: 142});
  });
});

describe("placeSubmenu", () => {
  it("opens to the right of the trigger, overlapping the parent menu", () => {
    expect(placeSubmenu({trigger: {left: 10, top: 40, right: 150, bottom: 72}, size: {width: 160, height: 100}, viewport: {width: 360, height: 240}}))
      .toEqual({left: 144, top: 36, side: "right"});
  });

  it("flips to the left at the right viewport edge", () => {
    expect(placeSubmenu({trigger: {left: 200, top: 40, right: 340, bottom: 72}, size: {width: 160, height: 100}, viewport: {width: 360, height: 240}}))
      .toEqual({left: 46, top: 36, side: "left"});
  });

  it("clamps into the viewport when neither side has room", () => {
    expect(placeSubmenu({trigger: {left: 70, top: 40, right: 310, bottom: 72}, size: {width: 160, height: 100}, viewport: {width: 360, height: 240}}))
      .toEqual({left: 8, top: 36, side: "left"});
  });

  it("clamps vertically at the bottom and top edges", () => {
    expect(placeSubmenu({trigger: {left: 10, top: 200, right: 150, bottom: 232}, size: {width: 160, height: 100}, viewport: {width: 360, height: 240}}).top).toBe(132);
    expect(placeSubmenu({trigger: {left: 10, top: 6, right: 150, bottom: 38}, size: {width: 160, height: 100}, viewport: {width: 360, height: 240}}).top).toBe(8);
  });
});
