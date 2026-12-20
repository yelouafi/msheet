import {expect, it} from "vitest";
import {getCellTextIndentSide, getCellTextIndentWidth, getCellTextLineLayout} from "../cell-text-line-layout";

it.each([
  {align: "left", authored: undefined, side: "left", width: 24},
  {align: "left", authored: "left", side: "left", width: 24},
  {align: "right", authored: "right", side: "right", width: 24},
  {align: "center", authored: "center", side: null, width: 0},
  {align: "center", authored: "centerAcrossSelection", side: null, width: 0},
  {align: "right", authored: undefined, side: null, width: 0},
] as const)("resolves $align authored $authored indent side without indenting General numbers", ({align, authored, side, width}) => {
  expect(getCellTextIndentSide(align, authored)).toBe(side);
  expect(getCellTextIndentWidth(side, 2)).toBe(width);
});

it.each([
  {align: "left", indent: 24, lineWidth: 64, numeric: false, anchor: 128, paint: "left", start: 128, end: 192},
  {align: "right", indent: 24, lineWidth: 64, numeric: false, anchor: 172, paint: "right", start: 108, end: 172},
  {align: "center", indent: 0, lineWidth: 64, numeric: false, anchor: 150, paint: "center", start: 118, end: 182},
  // 72 fits the unindented 92px box but exceeds the indented 68px box.
  {align: "right", indent: 24, lineWidth: 72, numeric: true, anchor: 104, paint: "left", start: 104, end: 176},
  {align: "right", indent: 0, lineWidth: 72, numeric: true, anchor: 196, paint: "right", start: 124, end: 196},
] as const)("places $align indent $indent numeric $numeric at $anchor", ({align, indent, lineWidth, numeric, anchor, paint, start, end}) => {
  expect(getCellTextLineLayout({align, indent, lineWidth, isNumeric: numeric, wrapStyle: "overflow",
    left: 100, width: 100, paddingX: 4, iconSlot: 0, clipLeft: 100, clipRight: 200, canOverflowLeft: false}))
    .toEqual({paintAlign: paint, anchorX: anchor, unclippedLeft: start, left: start, right: end});
});
