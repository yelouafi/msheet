import {expect, it} from "vitest";
import {WorkbookSheetTabPointerController} from "../workbook-sheet-tab-pointer";
const targets = ['a', 'b', 'c'].map((sheetId, i) => ({sheetId, midpoint: 50 + i * 100}));
const point = (x: number, pointerId = 1) => ({pointerId, x, y: 10});
it("ignores clicks and foreign pointers, then emits an end move without activation", () => {
  const pointer = new WorkbookSheetTabPointerController();
  expect(pointer.begin(point(20), 'a', ['a', 'b', 'c'], true)).toBe(true);
  expect(pointer.move(point(24), targets, true)).toBeNull();
  expect(pointer.finish(point(300, 2), targets, true)).toBeNull();
  expect(pointer.move(point(300), targets, true)).toEqual({sheetId: 'a', beforeSheetId: null});
  expect(pointer.finish(point(300), targets, true)).toEqual({kind: 'sheet.moveBefore', sheetId: 'a', beforeSheetId: null});
  expect(pointer.pointerId).toBeNull();
});
it("cancels on editing or changed tab order and omits a move to the same position", () => {
  const pointer = new WorkbookSheetTabPointerController();
  pointer.begin(point(20), 'a', ['a', 'b', 'c'], true);
  expect(pointer.finish(point(35), targets, true)).toBeNull();
  pointer.begin(point(20), 'a', ['a', 'b', 'c'], true);
  expect(pointer.move(point(300), targets, false)).toBeNull(); expect(pointer.pointerId).toBeNull();
  pointer.begin(point(20), 'a', ['a', 'b', 'c'], true);
  expect(pointer.finish(point(300), targets.slice(1), true)).toBeNull();
  pointer.begin(point(220), 'c', ['a', 'b', 'c'], true);
  expect(pointer.finish(point(0), targets, true)).toEqual({kind: 'sheet.moveBefore', sheetId: 'c', beforeSheetId: 'a'});
  expect(pointer.begin(point(0), 'a', ['a'], true)).toBe(false);
});
