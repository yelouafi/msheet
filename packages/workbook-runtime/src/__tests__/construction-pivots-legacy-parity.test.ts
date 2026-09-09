import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
const sheetId = "sheet-1", sourceId = "pivot-source-1";
async function fixture(selected = false) {
  const runtime = createWorkbookRuntime({rows: 60, cols: 16}, () => {});
  try {
    const values = [["Region", "Product", "Sales"], ["East", "Tea", "10"], ["West", "Coffee", "20"]];
    expect((await runtime.execute({kind: "cells.write", sheetId,
      writes: values.flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))})).status).toBe("committed");
    for (const [row, name] of [[10, "Sales report"], [20, "Archived sales report"]] as const)
      expect((await runtime.execute({kind: "pivot.create", sheetId, name, anchor: {row, col: 0},
        source: row === 10 ? {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}},
          fieldIds: ["region", "product", "sales"], refreshPolicy: "manual"} : {kind: "existing", sourceId},
        definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [],
          measures: [{id: `sales-${row}`, sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum"}]},
      })).status).toBe("committed");
    expect((await runtime.execute({kind: "table.create", sheetId, name: "Orders", start: {row: 40, col: 0}, end: {row: 42, col: 1}})).status).toBe("committed");
    const anchor = {cell: {row: 4, col: 4}, offsetX: 0, offsetY: 0, width: 320, height: 180};
    expect((await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Sales", zIndex: 0, anchor, chart: {title: "Sales", type: "column"}}})).status).toBe("committed");
    expect((await runtime.execute({kind: "slicer.create", definition: {sheetId, name: "Region", zIndex: 1,
      anchor: {...anchor, cell: {row: 10, col: 6}, width: 220, height: 280},
      slicer: {sourceId, fieldId: "region", pivotTableIds: ["pivot-1"], presentation: "list"}}})).status).toBe("committed");
    expect((await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Pivot chart", zIndex: 2,
      anchor: {...anchor, cell: {row: 24, col: 6}, width: 420, height: 260},
      chart: {type: "column", pivotChart: true, source: {kind: "pivotTableResult", pivotTableId: "pivot-1", orientation: "columns"}}}})).status).toBe("committed");
    if (selected) expect((await runtime.execute({kind: "slicer.setSelection", objectId: "object-2", values: ["East"]})).status).toBe("committed");
    return JSON.parse(JSON.stringify(runtime.snapshot().document()));
  } finally {runtime.dispose();}
}
function reject(document: Awaited<ReturnType<typeof fixture>>) {
  expect(loadWorkbookRuntime(document, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
}
it("round-trips the shared-source report and object construction fixture exactly", async () => {
  const document = await fixture(), loaded = loadWorkbookRuntime(document, {}, () => {});
  expect(loaded.status, JSON.stringify(loaded)).toBe("loaded");
  if (loaded.status === "loaded") {
    expect(loaded.runtime.snapshot().document()).toEqual(document);
    loaded.runtime.dispose();
  }
});
it("rejects blank custom table PivotTable and sheet-object identities", async () => {
  for (const [field, id] of [["tables", "table-1"], ["pivotTables", "pivot-1"], ["sheetObjects", "object-1"]]) {
    const document = await fixture(), owner = document[field][id];
    delete document[field][id]; owner.id = ""; document[field][""] = owner;
    reject(document);
  }
});
it("rejects the four original malformed Pivot range-source fields", async () => {
  for (const defect of ["revision", "refresh policy", "field count", "field identity"]) {
    const document = await fixture(), source = document.pivotSources[sourceId];
    if (defect === "revision") source.revision = 0;
    if (defect === "refresh policy") source.refreshPolicy = "bogus";
    if (defect === "field count") source.fieldIds = source.fieldIds.slice(0, 2);
    if (defect === "field identity") source.fieldIds = ["region", "region", "sales"];
    reject(document);
  }
});
it("rejects duplicate report names invalid result revisions and malformed definition metadata", async () => {
  for (const defect of ["name", "revision", "layout", "aggregate"]) {
    const document = await fixture(), pivot = document.pivotTables["pivot-1"];
    if (defect === "name") document.pivotTables["pivot-2"].name = "sales REPORT";
    if (defect === "revision") document.results.pivots["pivot-1"].resultRevision = -1;
    if (defect === "layout") pivot.definition.reportLayout = "bogus";
    if (defect === "aggregate") pivot.definition.measures[0].summarizeBy = "bogus";
    reject(document);
  }
});
it("rejects zero width nonfinite offsets and fractional object z-index", async () => {
  for (const defect of ["width", "offset", "z-index"]) {
    const document = await fixture(), object = document.sheetObjects["object-1"];
    if (defect === "width") object.anchor.width = 0;
    if (defect === "offset") object.anchor.offsetX = Infinity;
    if (defect === "z-index") object.zIndex = 1.5;
    reject(document);
  }
});
it("rejects slicers whose required report owner is missing", async () => {
  const document = await fixture(); document.sheetObjects["object-2"].slicer.pivotTableIds = ["missing-pivot-table"];
  reject(document);
});
it("rejects PivotCharts whose required report owner is missing", async () => {
  const document = await fixture(); document.sheetObjects["object-3"].chart.source.pivotTableId = "missing-pivot-table";
  reject(document);
});
it("rejects all eight original malformed raw slicer payloads", async () => {
  for (const patch of [{sourceId: " "}, {fieldId: {id: "field"}}, {pivotTableIds: "pivot-1"}, {pivotTableIds: [""]},
    {selectedMemberKeys: "E"}, {selectedMemberKeys: ["E", {key: "W"}]}, {presentation: "cards"}, {presentation: "timeline", timelineLevel: "week"}]) {
    const document = await fixture(); Object.assign(document.sheetObjects["object-2"].slicer, patch);
    reject(document);
  }
});
it("retains exact typed list and timeline slicer presentation metadata", async () => {
  for (const patch of [{presentation: "list", selectedMemberKeys: ["string:4:East"]},
    {presentation: "timeline", selectedMemberKeys: ["string:4:East"], timelineLevel: "month"}]) {
    const document = await fixture(true); Object.assign(document.sheetObjects["object-2"].slicer, patch);
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    expect(loaded.status, JSON.stringify(loaded)).toBe("loaded");
    if (loaded.status === "loaded") {
      expect(loaded.runtime.snapshot().object("object-2")).toMatchObject({slicer: patch});
      expect(loaded.runtime.snapshot().document()).toEqual(document);
      loaded.runtime.dispose();
    }
  }
});
it("rejects a saved slicer selection that disagrees with its connected report", async () => {
  const document = await fixture(); document.sheetObjects["object-2"].slicer.selectedMemberKeys = ["string:4:East"];
  expect(loadWorkbookRuntime(document, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument",
    message: "Selected slicer is missing a connected Pivot filter."});
});
