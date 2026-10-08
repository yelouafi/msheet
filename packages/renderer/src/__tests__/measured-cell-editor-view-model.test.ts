import { expect, it } from "vitest";
import { createWorkbookSession } from "@msheet/session";
import { createWorkbookGridFrame } from "../workbook-grid-frame";
import { createMeasuredGridCellEditorViewModel } from "../measured-cell-editor-view-model";
it("grows and shrinks around measured content while retaining the cell anchor and zoom", () => {
  const session = createWorkbookSession({}, () => {}); session.beginEdit("text");
  const model = createWorkbookGridFrame(session.snapshot(), {width: 700, height: 350, scrollLeft: 0, scrollTop: 0}, {zoom: 2}).editor!;
  const grown = createMeasuredGridCellEditorViewModel(model, {width: 500, height: 160});
  expect(grown.borderWidth).toBe(4);
  expect(grown.width).toBe(516);
  expect(grown.height).toBe(168);
  expect(grown.rect.left).toBe(model.rect.left); expect(grown.rect.top).toBe(model.rect.top);
  const shrunk = createMeasuredGridCellEditorViewModel(model, {width: 1, height: 1});
  expect(shrunk.width).toBe(model.cellWidth);
  expect(shrunk.height).toBeGreaterThanOrEqual(model.cellHeight);
  expect(createMeasuredGridCellEditorViewModel(model, {width: Infinity, height: NaN})).toEqual(createMeasuredGridCellEditorViewModel(model, null));
  session.dispose();
});
