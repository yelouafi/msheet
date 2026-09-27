import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must not load the legacy workbook");});
import {createWorkbookSession} from "@msheet/session/runtime";
import {buildGridLayoutMetrics} from "@msheet/grid-layout";
import {buildGridRenderTransaction} from "../transaction";
import {createWorkbookCheckboxOverlays} from "../workbook-checkbox-overlay";

it("places executable checkbox targets in the scrolled pane", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    const cell = {row: 7, col: 3};
    expect((await session.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {
      ranges: [{start: cell, end: cell}], condition: {kind: "boolean"}, allowBlank: true, invalidBehavior: "reject",
    }})).status).toBe("committed");
    const layout = buildGridLayoutMetrics({rows: 20, cols: 10, defaultColumnWidth: 100, defaultRowHeight: 30});
    const renderTransaction = buildGridRenderTransaction({layout, chrome: {columnHeaderHeight: 24, rowHeaderWidth: 50},
      viewport: {height: 350, width: 420, scrollLeft: 100, scrollTop: 150}});
    const snapshot = session.snapshot();
    const overlays = createWorkbookCheckboxOverlays(snapshot, layout, renderTransaction);
    expect(overlays).toHaveLength(1);
    expect(overlays[0]).toMatchObject({buttonRect: {height: 18, left: 241, top: 66, width: 18}, readModel: {state: "blank", coord: cell}});
    expect((await session.execute(overlays[0].readModel.toggleCommand)).status).toBe("committed");
    expect(session.snapshot().workbook.cell("sheet-1", cell)?.value).toBe(true);
    expect(createWorkbookCheckboxOverlays(snapshot, layout, renderTransaction)).toEqual(overlays);
  } finally {session.dispose();}
});
