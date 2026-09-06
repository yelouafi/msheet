import { expect, it } from "vitest";
import { preparePivotRemoval } from "../features/pivot-removal";
import type { AuthoredPivot } from "../model/workbook";
import { ownData } from "../internal/owned-data";

it("removes deleted owners and reports surviving Pivot refresh obligations without mutating definitions", () => {
  const pivot = ownData<AuthoredPivot>({id: "pivot", name: "Pivot", sheetId: "kept", sourceId: "source", anchor: {row: 0, col: 0}, definition: {
    rowFieldIds: [], columnFieldIds: [], measures: [], collapsedRowMemberIds: [], collapsedColumnMemberIds: [],
    grandTotalMode: "off", subtotals: [], reportLayout: "compact", repeatItemLabels: false,
    dateGroupings: [], numericGroupings: [], manualGroupings: [], showItemsWithNoDataFieldIds: [], sort: [],
    style: {styleId: "none", showRowHeaders: true, showColumnHeaders: true, bandedRows: false, bandedColumns: false},
    filters: [
      {id: "removed", kind: "slicerItems", slicerId: "slicer", fieldId: "field", mode: "include", items: ["A"]},
      {id: "kept", kind: "items", fieldId: "field", mode: "exclude", items: ["B"]},
    ],
  }});
  const input = ownData({pivot, deleted: {...pivot, id: "deleted"}});
  const result = preparePivotRemoval(input, ["deleted"], ["slicer"]);
  expect(result.refreshPivotIds).toEqual(["pivot"]);
  expect(result.pivots.deleted).toBeUndefined();
  expect(result.pivots.pivot.definition.filters.map(filter => filter.id)).toEqual(["kept"]);
  expect(pivot.definition.filters).toHaveLength(2);
  expect(preparePivotRemoval(input, [], []).pivots.pivot).toBe(pivot);
});
