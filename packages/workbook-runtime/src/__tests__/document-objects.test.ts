import { expect, it, vi } from "vitest";
import { decodeDocumentObjects } from "../decode-document-objects";
import { decodeDocumentPivotSources } from "../features/document-pivot-sources";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const sheets = {s: {gridRows: 20, gridCols: 20}}, tables = {t: {id: "t", columns: [{id: "column"}]}};
const range = {start: {row: 0, col: 0}, end: {row: 2, col: 0}};
const sources = decodeDocumentPivotSources({
  r: {id: "r", kind: "range", revision: 1, refreshPolicy: "manual", sheetId: "s", range, fieldIds: ["field"]},
  g: {id: "g", kind: "region", revision: 1, refreshPolicy: "manual", sheetId: "s", headerRow: null,
    dataRange: range, fields: [{id: "region-field", name: "Field", sourceColumn: 0}]},
  t: {id: "t", kind: "table", revision: 1, refreshPolicy: "manual", tableId: "t"},
}, sheets, tables, budget());
const owners = {sheets, tables, names: {}, sources,
  pivots: {r: {id: "r", sourceId: "r"}, g: {id: "g", sourceId: "g"}, t: {id: "t", sourceId: "t"}}};
const header = (id: string, kind: string) => ({id, kind, name: id, sheetId: "s", zIndex: 0,
  anchor: {cell: {row: 0, col: 0}, offsetX: -3, offsetY: 0, width: 240, height: 160}});
const decode = (input: unknown) => decodeDocumentObjects(input, owners, budget());

it("composes mixed objects into an owned catalog and preserves empty chart metadata", () => {
  const input = {c: {...header("c", "chart"), chart: {title: " Report ", source: {kind: "table", tableId: "t", orientation: "columns"}}},
    empty: header("empty", "chart"), i: {...header("i", "image"), image: {contentType: "image/png", data: "YQ=="}},
    p: {...header("p", "chart"), chart: {pivotChart: true, source: {kind: "pivotTableResult", pivotTableId: "r", orientation: "rows"}}}};
  const result = decode(input);
  expect(result).toEqual(input);
  input.c.chart.title = "Changed"; input.i.image.data = "Yg==";
  expect(result.c.kind === "chart" && result.c.chart?.title).toBe(" Report ");
  expect(result.i.kind === "image" && result.i.image.data).toBe("YQ==");
  expect(Object.isFrozen(result.c.anchor.cell)).toBe(true);
  expect(Object.isFrozen(result)).toBe(true);
});

it("resolves slicer field ownership for range, region and table sources", () => {
  for (const [id, fieldId] of [["r", "field"], ["g", "region-field"], ["t", "column"]]) {
    const input = {x: {...header("x", "slicer"), slicer: {sourceId: id, fieldId, pivotTableIds: [id], selectedMemberKeys: ["retired"]}}};
    expect(decode(input)).toEqual(input);
    expect(() => decode({x: {...input.x, slicer: {...input.x.slicer, fieldId: "missing"}}})).toThrow(TypeError);
    expect(() => decode({x: {...input.x, slicer: {...input.x.slicer, pivotTableIds: [id === "r" ? "g" : "r"]}}})).toThrow(TypeError);
  }
});

it("rejects missing payloads and late failures without mutating inputs or decoded owners", () => {
  for (const kind of ["image", "slicer"]) expect(() => decode({x: header("x", kind)})).toThrow(TypeError);
  const input = {first: {...header("first", "image"), image: {contentType: "image/png", data: "YQ=="}},
    last: {...header("last", "chart"), chart: {pivotChart: true, source: {kind: "pivotTableResult", pivotTableId: "missing", orientation: "rows"}}}};
  const before = JSON.stringify({input, owners});
  expect(() => decode(input)).toThrow(TypeError);
  expect(JSON.stringify({input, owners})).toBe(before);
});

it("rejects payload accessors without executing them and uses one shared budget", () => {
  const getter = vi.fn(() => "r"), slicer = {fieldId: "field", pivotTableIds: ["r"]};
  Object.defineProperty(slicer, "sourceId", {get: getter, enumerable: true});
  expect(() => decode({x: {...header("x", "slicer"), slicer}})).toThrow(TypeError);
  expect(getter).not.toHaveBeenCalled();
  const input = {a: {...header("a", "slicer"), slicer: {sourceId: "t", fieldId: "column", pivotTableIds: ["t"]}},
    b: {...header("b", "slicer"), slicer: {sourceId: "t", fieldId: "column", pivotTableIds: ["t"]}}};
  expect(() => decodeDocumentObjects(input, owners, budget({maxDependencyEdges: 1}))).toThrow("Calculation limit");
});
