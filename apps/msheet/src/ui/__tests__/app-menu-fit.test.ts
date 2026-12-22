import {expect, it} from "vitest";
import {fitAppMenuCategories} from "../use-app-menu-collapse";

it("fits the longest category prefix, charging for More only when a category is collapsed", () => {
  const widths = [40, 42, 48, 56, 60, 60];
  expect([305, 306, 307].map(width => fitAppMenuCategories(widths, 32, width))).toEqual([5, 6, 6]);
  expect([277, 278, 279].map(width => fitAppMenuCategories(widths, 32, width))).toEqual([4, 5, 5]);
  expect([217, 218, 219].map(width => fitAppMenuCategories(widths, 32, width))).toEqual([3, 4, 4]);
  expect([161, 162, 163].map(width => fitAppMenuCategories(widths, 32, width))).toEqual([2, 3, 3]);
  expect([113, 114, 115].map(width => fitAppMenuCategories(widths, 32, width))).toEqual([1, 2, 2]);
  expect([71, 72, 73].map(width => fitAppMenuCategories(widths, 32, width))).toEqual([0, 1, 1]);
  expect([31, 32, 33].map(width => fitAppMenuCategories(widths, 32, width))).toEqual([0, 0, 0]);
  expect(fitAppMenuCategories([20, 30, 19], 32, 68)).toBe(1);
});
