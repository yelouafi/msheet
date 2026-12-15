import {expect, it} from "vitest";
import type {AuthoredRangeFilter} from "../model/workbook";
import {DEFAULT_SPREADSHEET_TABLE_STYLE_OPTIONS} from "@msheet/core/tables";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults} from "@msheet/core/protection";
import {loadWorkbookRuntime} from "../create-workbook-runtime";
import {WorkbookRuntime} from "../WorkbookRuntime";
import type {WorkbookFilterTarget} from "../commands";
import {createWorkbookSnapshot} from "../create-workbook-snapshot";
import {createWorkbookFormulaEnvironment} from "../captured-formula-function-packs";
import {DEFAULT_CALCULATION_LIMITS} from "../model/calculation-limits";
import {ownData, type Immutable} from "../internal/owned-data";
import {prepareWorkbookCommand} from "../prepare-command";

const sheetId = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 2, col: 0}};
const fixtures = [
  ["active range", false, "available"], ["active table", true, "available"],
  ["outside criteria", false, "noCriteria"], ["empty body", false, "noCriteria"],
  ["no criteria", false, "noCriteria"], ["hidden header", true, "noCriteria"],
  ["protected", false, "worksheetProtected"], ["autoFilter allowed", false, "available"],
  ["protected", true, "worksheetProtected"], ["autoFilter allowed", true, "available"],
  ["missing filterId", false, "noFilter"], ["missing table", true, "noFilter"],
  ["table without filter", true, "noCriteria"], ["wrong sheet", true, "noFilter"],
  ["extra key", false, "noFilter"], ["null filterId", false, "noFilter"],
  ["omitted filterId", false, "available"],
  ["protected empty criteria", false, "worksheetProtected"],
  ["protected missing filterId", false, "noFilter"],
  ["protected table without filter", true, "noCriteria"],
] as const;
it.each(fixtures)("filterReapplyStatus agrees with preparation: %s", async (scenario, table, expected) => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 5}, () => {});
  try {
    const target: WorkbookFilterTarget = table ? {kind: "table", sheetId, tableId: "table-1"} : {kind: "range", sheetId, filterId: "default"};
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "Kind"}, {row: 1, col: 0, input: "A"}, {row: 2, col: 0, input: "B"},
    ]})).status).toBe("committed");
    if (table) expect((await runtime.execute({kind: "table.create", sheetId, ...range})).status).toBe("committed");
    expect((await runtime.execute({kind: "filter.set", target, ...(table ? {} : {range}), criteria: {0: {type: "equals", value: "A"}}})).status).toBe("committed");
    if (scenario === "table without filter" || scenario === "protected table without filter") expect((await runtime.execute({kind: "filter.remove", target})).status).toBe("committed");
    if (scenario === "wrong sheet") expect((await runtime.execute({kind: "sheet.create", name: "Other"})).status).toBe("committed");
    if (scenario === "protected empty criteria") expect((await runtime.execute({kind: "filter.set", target, criteria: {}})).status).toBe("committed");
    if (scenario.startsWith("protected") || scenario === "autoFilter allowed") expect((await runtime.execute({kind: "sheet.protect", sheetId,
      definition: {permissions: {...defaults, autoFilter: scenario === "autoFilter allowed"}}})).status).toBe("committed");
    const version = runtime.read(), sheet = version.state.document.sheets[sheetId], filter = sheet.filters?.default;
    // Native decode rejects out-of-region criteria; compare both readers on the
    // same generated candidate, without weakening the document boundary.
    let candidate = version;
    if (scenario === "outside criteria" || scenario === "empty body" || scenario === "no criteria") {
      const nextFilter: Immutable<AuthoredRangeFilter> = {...filter!, hiddenRows: {},
        range: scenario === "empty body" ? {start: range.start, end: range.start} : filter!.range,
        criteria: scenario === "outside criteria" ? {1: {type: "equals", value: "A"}} : scenario === "no criteria" ? {} : filter!.criteria};
      candidate = {...version, state: ownData({...version.state, document: {...version.state.document,
        sheets: {...version.state.document.sheets, [sheetId]: {...sheet, filters: {default: nextFilter}}}}})};
    } else if (scenario === "hidden header") {
      const table = version.state.document.tables["table-1"];
      candidate = {...version, state: ownData({...version.state, document: {...version.state.document,
        tables: {...version.state.document.tables, "table-1": {...table,
          style: {...DEFAULT_SPREADSHEET_TABLE_STYLE_OPTIONS, ...table.style, showHeaderRow: false}}}}})};
    }
    const query: WorkbookFilterTarget = scenario === "missing filterId" || scenario === "protected missing filterId" ? {kind: "range", sheetId, filterId: "missing"}
      : scenario === "missing table" ? {kind: "table", sheetId, tableId: "missing"}
      : scenario === "wrong sheet" ? {kind: "table", sheetId: "sheet-2", tableId: "table-1"}
      : scenario === "extra key" ? {...target, row: 0} as unknown as WorkbookFilterTarget
      : scenario === "null filterId" ? {kind: "range", sheetId, filterId: null} as unknown as WorkbookFilterTarget
      : scenario === "omitted filterId" ? {kind: "range", sheetId} : target;
    const registry = createWorkbookFormulaEnvironment({});
    const snapshot = createWorkbookSnapshot(candidate, DEFAULT_CALCULATION_LIMITS, registry);
    const status = snapshot.filterReapplyStatus(query);
    const result = prepareWorkbookCommand(candidate, ownData({kind: "filter.reapply", target: query}), registry);
    expect(status).toBe(expected);
    expect(status === "available").toBe(result.status !== "rejected");
    if (expected !== "available") expect(result).toMatchObject({status: "rejected", code:
      expected === "noCriteria" ? "noActiveFilterCriteria" : expected === "noFilter" ? "invalidFilterTarget" : "worksheetProtected"});
    expect(runtime.snapshot().revision).toBe(version.revision);
  } finally {runtime.dispose();}
});

// Availability classifies authored definitions; evaluation cost is intentionally
// deferred to execute, which can reject an available filter under default limits.
it("filterReapplyStatus allows the documented default-limits calculationLimit exception", async () => {
  const seed = new WorkbookRuntime({rows: 1001, cols: 1}, () => {});
  const document = seed.snapshot().document(); seed.dispose();
  const loaded = loadWorkbookRuntime({...document, sheets: {...document.sheets, [sheetId]: {...document.sheets[sheetId],
    filters: {default: {range: {start: {row: 0, col: 0}, end: {row: 1000, col: 0}}, hasHeaders: true, hasTotals: false,
      criteria: {0: {type: "oneOf", values: Array.from({length: 1000}, (_, i) => String(i))}}, hiddenRows: {}}}}}}, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    const runtime = loaded.runtime, before = runtime.snapshot();
    const target = {kind: "range" as const, sheetId};
    expect(before.filterReapplyStatus(target)).toBe("available");
    expect(await runtime.execute({kind: "filter.reapply", target})).toMatchObject({status: "rejected", code: "calculationLimit",
      message: "Calculation limit exceeded: maxDependencyEdges"});
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().sheet(sheetId).filters.default.hiddenRows).toEqual({});
  } finally {loaded.runtime.dispose();}
});
