import {expect, it} from "vitest";
import {WorkbookPivotFieldPointerController} from "../workbook-pivot-field-pointer";
const pointer = (x: number, y = 10, pointerId = 1) => ({x, y, pointerId});
const command = {kind: "session.editPivotField" as const, pivotId: "p", sheetId: "s", expectedRevision: 3,
  edit: {kind: "move" as const, itemId: "f", fromArea: "rows" as const, toArea: "columns" as const}};
const targets = [{id: "columns:0", left: 30, top: 0, right: 60, bottom: 30, command}];
it("commits only a matching pointer drag ending inside an enabled target", () => {
  const controller = new WorkbookPivotFieldPointerController();
  expect(controller.begin(pointer(10), 3, false)).toBe(false);
  expect(controller.begin(pointer(10), 3, true)).toBe(true);
  expect(controller.begin(pointer(12), 3, true)).toBe(false);
  expect(controller.move(pointer(14), targets, 3, true)).toBeNull();
  expect(controller.finish(pointer(40, 10, 2), targets, 3, true)).toBeNull();
  expect(controller.pointerId).toBe(1);
  expect(controller.move(pointer(40), targets, 3, true)?.id).toBe("columns:0");
  expect(controller.finish(pointer(40), targets, 3, true)).toEqual(command);
  expect(controller.finish(pointer(40), targets, 3, true)).toBeNull();
  controller.begin(pointer(10), 3, true);
  expect(controller.finish(pointer(70), targets, 3, true)).toBeNull();
  controller.begin(pointer(10), 3, true);
  expect(controller.finish(pointer(40), [{...targets[0], command: null}], 3, true)).toBeNull();
});
it("cancels when the revision, availability or coordinates change", () => {
  const controller = new WorkbookPivotFieldPointerController();
  for (const [revision, enabled, x] of [[4, true, 40], [3, false, 40], [3, true, NaN]] as const) {
    controller.begin(pointer(10), 3, true);
    expect(controller.finish(pointer(x), targets, revision, enabled)).toBeNull();
    expect(controller.pointerId).toBeNull();
  }
  controller.begin(pointer(10), 3, true); controller.cancel();
  expect(controller.finish(pointer(40), targets, 3, true)).toBeNull();
});
