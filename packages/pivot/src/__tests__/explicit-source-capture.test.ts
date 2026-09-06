import { expect, it } from "vitest";
import { numberBackend } from "@msheet/core/numeric";
import { capturePivotSourceGeometry, createPivotRegionSource, resolvePivotRegionSource, type PivotTableSourceGeometry, type PivotTableSource } from "../source";

const source: PivotTableSource = {id: "source", kind: "table", tableId: "departing", revision: 7, refreshPolicy: "manual"};
const geometry = (): PivotTableSourceGeometry => ({sheetId: "sheet", fields: [{id: "stable", name: " Amount ", sourceColumn: 2}],
  headerRow: null, dataRange: {start: {row: 0, col: 2}, end: {row: 1, col: 2}}});
const grid = {rows: 100, cols: 100};

it("captures headerless first records using explicit stable fields without table access", () => {
  const input = geometry(), readRows = new Set<number>();
  const result = capturePivotSourceGeometry(source, input, {grid, hasSheet: () => true,
    getCellData: (sheet, row, col) => {
      expect(sheet).toBe("sheet"); expect(col).toBe(2); readRows.add(row);
      return {input: String(row + 1), value: numberBackend.fromNumber(row + 1)};
    }});
  expect(readRows).toEqual(new Set([0, 1]));
  expect(result.fields).toEqual([{id: "stable", name: "Amount", sourceColumn: 2, kind: "number"}]);
  expect(result.records.map(record => record.stable)).toEqual([numberBackend.fromNumber(1), numberBackend.fromNumber(2)]);
  expect(result.source).toEqual(source);
  input.fields[0].name = "Changed"; input.dataRange!.start.row = 40;
  expect(result.fields[0].name).toBe("Amount"); expect(result.dataRange!.start.row).toBe(0);
});

it("retains an empty schema without reading a fictitious header or total cell", () => {
  const input = {...geometry(), dataRange: null};
  const result = capturePivotSourceGeometry(source, input, {grid, hasSheet: () => true, getCellData: () => {throw new Error("Must not read cells");}});
  expect(result).toMatchObject({headerRow: null, dataRange: null, sourceRows: [], records: [], fields: [{id: "stable", name: "Amount", kind: "blank"}]});
});

it("validates the entire schema and header/data separation before invoking readers", () => {
  const inputs: PivotTableSourceGeometry[] = [
    {...geometry(), headerRow: 0}, {...geometry(), headerRow: -1},
    {...geometry(), fields: []}, {...geometry(), fields: [{id: "stable", name: "Amount", sourceColumn: 3}]},
    {...geometry(), fields: [{id: "a", name: "A", sourceColumn: 2}, {id: "b", name: "B", sourceColumn: 2}]},
    {...geometry(), dataRange: {start: {row: 3, col: 2}, end: {row: 1, col: 2}}},
    {...geometry(), dataRange: {start: {row: 0, col: 2}, end: {row: 100, col: 2}}},
  ];
  for (const input of inputs) {
    let reads = 0;
    expect(() => capturePivotSourceGeometry(source, input, {grid, hasSheet: () => true, getCellData: () => {reads++; return undefined;}})).toThrow();
    expect(reads).toBe(0);
  }
});

it("constructs owned serializable region descriptors and resolves them without a table", () => {
  const input = {...geometry(), id: "region", refreshPolicy: "onSourceChange" as const};
  const created = createPivotRegionSource(input, grid);
  input.fields[0].name = "Changed";
  input.dataRange!.start.row = 10;
  const saved = JSON.parse(JSON.stringify(created));
  const result = resolvePivotRegionSource(saved, {grid, hasSheet: () => true, getCellData: (_id, row) => ({input: String(row), value: numberBackend.fromNumber(row)})});
  expect(result.source).toEqual(created);
  expect(result.source.kind).toBe("region");
  expect(result.fields[0].name).toBe("Amount");
  expect(result.sourceRows).toEqual([0, 1]);
  saved.fields[0].id = "changed";
  expect(result.source.fields[0].id).toBe("stable");
});

it("requires explicit emptiness and rejects invalid region refresh policies", () => {
  const input = {...geometry(), id: "region"};
  for (const patch of [{dataRange: undefined}, {dataRange: false}, {dataRange: 0}, {fields: null}, {headerRow: undefined}, {refreshPolicy: "unknown"}])
    expect(() => createPivotRegionSource({...input, ...patch} as unknown as Parameters<typeof createPivotRegionSource>[0], grid)).toThrow();
  const empty = createPivotRegionSource({...input, dataRange: null}, grid);
  expect(empty.refreshPolicy).toBe("manual");
  expect(empty.fields).toHaveLength(1);
});
