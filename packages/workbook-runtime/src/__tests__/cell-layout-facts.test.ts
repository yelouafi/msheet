import {expect, it} from "vitest";
import type {CellRange} from "@msheet/core/types";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {createWorkbookSnapshot, type WorkbookSnapshot} from "../create-workbook-snapshot";
import {createFormulaEnvironment} from "../formula-environment";
import {CellEditor} from "../internal/cell-store";
import {ownData} from "../internal/owned-data";
import {resolveCalculationLimits} from "../model/calculation-limits";
import type {GeneratedCell} from "../model/generated-sheet";
import type {AuthoredCell} from "../model/workbook";

const sheetId = "sheet-1";
function differential(snapshot: WorkbookSnapshot, range: CellRange) {
  const facts = snapshot.cellLayoutFacts(sheetId, range), cells = snapshot.cells(sheetId, range);
  // Compare both directions at every coordinate, including omitted region blanks.
  for (let row = Math.min(range.start.row, range.end.row); row <= Math.max(range.start.row, range.end.row); row++) {
    for (let col = Math.min(range.start.col, range.end.col); col <= Math.max(range.start.col, range.end.col); col++) {
      const fact = facts.find(entry => entry.row === row && entry.col === col);
      const cell = cells.find(entry => entry.row === row && entry.col === col)?.cell;
      if (fact) expect(fact).toEqual({row, col, hasValue: cell?.value !== null,
        ...(cell?.format?.align === undefined ? {} : {align: cell.format.align})});
      else {expect(cell?.value ?? null).toBeNull(); expect(cell?.format?.align).toBeUndefined();}
    }
  }
  expect(Object.isFrozen(facts)).toBe(true);
  for (const fact of facts) expect(Object.isFrozen(fact)).toBe(true);
  return facts;
}

it("reads sparse row-major layout facts for literals, empty formulas, errors, formatted blanks, spills and merge records", async () => {
  const runtime = new WorkbookRuntime({rows: 6, cols: 5}, () => {});
  try {
    expect((await runtime.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "42"}, {row: 0, col: 1, input: '=""'},
        {row: 3, col: 0, input: "FALSE"}, {row: 3, col: 1, input: "0"},
        {row: 1, col: 0, input: "=1/0"}, {row: 2, col: 1, input: "={1,2}"}, {row: 4, col: 0, input: "anchor"}]},
      {kind: "cells.format", sheetId, writes: [{row: 1, col: 2, format: {align: "centerAcrossSelection"}},
        {row: 2, col: 2, format: {align: "right"}}, {row: 4, col: 0, format: {align: "left"}}]},
      {kind: "cells.merge", sheetId, range: {start: {row: 4, col: 0}, end: {row: 5, col: 1}}, mode: "all", coveredContent: "discard"},
    ]})).status).toBe("committed");
    const snapshot = runtime.snapshot(), range = {start: {row: 5, col: 4}, end: {row: 0, col: 0}};
    const facts = differential(snapshot, range);
    expect(facts).toEqual([
      {row: 0, col: 0, hasValue: true}, {row: 0, col: 1, hasValue: true},
      {row: 1, col: 0, hasValue: true}, {row: 1, col: 2, hasValue: false, align: "centerAcrossSelection"},
      {row: 2, col: 1, hasValue: true}, {row: 2, col: 2, hasValue: true, align: "right"},
      {row: 3, col: 0, hasValue: true}, {row: 3, col: 1, hasValue: true},
      {row: 4, col: 0, hasValue: true, align: "left"},
    ]);
    expect(facts).toHaveLength(9);
    expect(snapshot.cell(sheetId, {row: 3, col: 0})?.value).toBe(false);
    expect(snapshot.cell(sheetId, {row: 3, col: 1})?.value).toEqual({kind: "number", value: 0});
    expect(snapshot.cells(sheetId, range)).toHaveLength(9);
    expect(snapshot.cell(sheetId, {row: 5, col: 1})).toBeUndefined();
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 1, input: ""}]})).status).toBe("committed");
    expect(snapshot.cellLayoutFacts(sheetId, range)).toEqual(facts);
    expect(runtime.snapshot().cellLayoutFacts(sheetId, range)).toHaveLength(8);
    expect(runtime.snapshot().cellLayoutFacts(sheetId, range)[4]).toEqual({row: 2, col: 2, hasValue: false, align: "right"});
  } finally {runtime.dispose();}
});

it("reads pivot output values and nulls with authored alignment rather than generated presentation", async () => {
  const runtime = new WorkbookRuntime({rows: 15, cols: 10}, () => {});
  try {
    expect((await runtime.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [["Region", "Year", "Sales"], ["East", "2025", "10"], ["West", "2026", "20"]]
        .flatMap((values, row) => values.map((input, col) => ({row, col, input})))},
      {kind: "cells.format", sheetId, writes: [{row: 7, col: 7, format: {align: "centerAcrossSelection"}},
        {row: 7, col: 6, format: {align: "right"}}]},
      {kind: "pivot.create", name: "Report", sheetId, anchor: {row: 5, col: 5},
        source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}, fieldIds: ["region", "year", "sales"]},
        definition: {rowFieldIds: ["region"], columnFieldIds: ["year"], filters: [],
          measures: [{id: "sum", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum", displayFormat: "0.00"}]}},
    ]})).status).toBe("committed");
    const snapshot = runtime.snapshot(), range = {start: {row: 7, col: 5}, end: {row: 7, col: 9}};
    expect(differential(snapshot, range)).toEqual([
      {row: 7, col: 5, hasValue: true}, {row: 7, col: 6, hasValue: true, align: "right"},
      {row: 7, col: 7, hasValue: false, align: "centerAcrossSelection"}, {row: 7, col: 8, hasValue: true},
    ]);
    expect(snapshot.cellLayoutFacts(sheetId, range)).toHaveLength(4);
    expect(snapshot.cells(sheetId, range)).toHaveLength(4);
    expect(snapshot.cell(sheetId, {row: 7, col: 6})).toMatchObject({value: {kind: "number", value: 10}, format: {align: "right", displayFormat: "0.00"}});
    // A literal cannot be placed under a Pivot through commands: placement and
    // writes reject collisions. A formatted blank is a valid retained record.
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 7, col: 7, input: "9"}]})).status).toBe("rejected");
    expect(runtime.snapshot()).toBe(snapshot);
  } finally {runtime.dispose();}
});

it("reads generated FALSE and zero while omitting unrecorded region blanks and keeping authored blank alignment", () => {
  const runtime = new WorkbookRuntime({rows: 3, cols: 3}, () => {}), version = runtime.read();
  const authored = new CellEditor<AuthoredCell>(null);
  authored.set(1, 1, {content: {kind: "literal", input: "", value: null}, format: {align: "centerAcrossSelection"}});
  const generated = new CellEditor<GeneratedCell>(null);
  generated.set(0, 0, {pivotId: "pivot-1", value: false});
  generated.set(0, 1, {pivotId: "pivot-1", value: {kind: "number", value: 0}});
  // A sparse retained Pivot layout can own blanks without generated records.
  const state = ownData({...version.state, document: {...version.state.document, sheets: {...version.state.document.sheets,
    [sheetId]: {...version.state.document.sheets[sheetId], cells: authored.finish().cells}}},
    calculation: {...version.state.calculation, generated: {[sheetId]: {cells: generated.finish().cells,
      regions: [{sheetId, anchor: {row: 0, col: 0}, width: 2, height: 2, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}}]}}}});
  const snapshot = createWorkbookSnapshot({revision: version.revision, state}, resolveCalculationLimits(), createFormulaEnvironment([]));
  const range = {start: {row: 0, col: 0}, end: {row: 2, col: 2}};
  expect(differential(snapshot, range)).toEqual([
    {row: 0, col: 0, hasValue: true}, {row: 0, col: 1, hasValue: true},
    {row: 1, col: 1, hasValue: false, align: "centerAcrossSelection"},
  ]);
  expect(snapshot.cell(sheetId, {row: 0, col: 0})?.value).toBe(false);
  expect(snapshot.cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 0});
  expect(snapshot.cellLayoutFacts(sheetId, range)).toHaveLength(3);
  expect(snapshot.cells(sheetId, range)).toHaveLength(4);
  runtime.dispose();
});

it("preserves the missing candidate formula result guard in both reads", async () => {
  const runtime = new WorkbookRuntime({rows: 2, cols: 2}, () => {});
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=1"}]})).status).toBe("committed");
  const version = runtime.read(), state = ownData({...version.state, calculation: {...version.state.calculation, cells: {}}});
  const snapshot = createWorkbookSnapshot({revision: version.revision, state}, resolveCalculationLimits(), createFormulaEnvironment([]));
  const range = {start: {row: 0, col: 0}, end: {row: 0, col: 0}};
  expect(() => snapshot.cellLayoutFacts(sheetId, range)).toThrow("Cell formula has no candidate calculation result.");
  expect(() => snapshot.cells(sheetId, range)).toThrow("Cell formula has no candidate calculation result.");
  runtime.dispose();
});

it("validates layout ranges exactly like cells without clipping", () => {
  const runtime = new WorkbookRuntime({rows: 2, cols: 2}, () => {}), snapshot = runtime.snapshot();
  const range = {start: {row: 0, col: 0}, end: {row: 1, col: 1}};
  expect(snapshot.cellLayoutFacts(sheetId, range)).toEqual([]);
  for (const read of [snapshot.cells, snapshot.cellLayoutFacts]) {
    expect(() => read("missing", range)).toThrow("Snapshot worksheet does not exist.");
    expect(() => read(sheetId, {...range, sheet: "Sheet1"})).toThrow("Snapshot range must be local to its worksheet.");
    for (const col of [-1, 0.5, 2, Infinity]) expect(() => read(sheetId, {...range, end: {row: 1, col}})).toThrow("Snapshot cell is outside the worksheet.");
  }
  runtime.dispose();
});

it.each(["maxArrayCells", "maxCellReads", "maxMaterializedCells"] as const)("charges layout region area against %s like cells", limit => {
  const runtime = new WorkbookRuntime({rows: 3, cols: 3, calculationLimits: {[limit]: 3}}, () => {}), snapshot = runtime.snapshot();
  for (const read of [snapshot.cells, snapshot.cellLayoutFacts]) {
    expect(() => read(sheetId, {start: {row: 0, col: 0}, end: {row: 1, col: 1}})).toThrow(`Calculation limit exceeded: ${limit}`);
    expect(read(sheetId, {start: {row: 0, col: 0}, end: {row: 0, col: 2}})).toEqual([]);
  }
  runtime.dispose();
});

it("charges generated-region dependency edges per stored non-generated layout record rather than every coordinate", () => {
  const runtime = new WorkbookRuntime({rows: 2, cols: 3}, () => {});
  try {
    const version = runtime.read(), authored = new CellEditor<AuthoredCell>(null);
    authored.set(0, 1, {content: {kind: "literal", input: "", value: null}, format: {align: "right"}});
    authored.set(1, 2, {content: {kind: "literal", input: "", value: null}, format: {align: "centerAcrossSelection"}});
    const generated = new CellEditor<GeneratedCell>(null);
    generated.set(0, 0, {pivotId: "pivot-1", value: false});
    const range = {start: {row: 0, col: 0}, end: {row: 1, col: 2}};
    const state = ownData({...version.state, document: {...version.state.document, sheets: {...version.state.document.sheets,
      [sheetId]: {...version.state.document.sheets[sheetId], cells: authored.finish().cells}}},
      calculation: {...version.state.calculation, generated: {[sheetId]: {cells: generated.finish().cells,
        regions: [{sheetId, anchor: {row: 0, col: 0}, width: 3, height: 2, range}]}}}});
    const snapshotWithLimit = (maxDependencyEdges: number) => createWorkbookSnapshot({revision: version.revision, state},
      resolveCalculationLimits({maxDependencyEdges}), createFormulaEnvironment([]));
    const snapshot = snapshotWithLimit(2), facts = snapshot.cellLayoutFacts(sheetId, range);
    expect(facts).toHaveLength(3);
    expect(facts).toEqual([
      {row: 0, col: 0, hasValue: true}, {row: 0, col: 1, hasValue: false, align: "right"},
      {row: 1, col: 2, hasValue: false, align: "centerAcrossSelection"},
    ]);
    expect(() => snapshot.cells(sheetId, range)).toThrow("Calculation limit exceeded: maxDependencyEdges");
    expect(() => snapshotWithLimit(1).cellLayoutFacts(sheetId, range)).toThrow("Calculation limit exceeded: maxDependencyEdges");
    const cells = snapshotWithLimit(5).cells(sheetId, range);
    expect(cells).toHaveLength(6);
    expect(cells).toEqual([
      {row: 0, col: 0, cell: {input: "", value: false}},
      {row: 0, col: 1, cell: {input: "", value: null, format: {align: "right"}}},
      {row: 0, col: 2, cell: {input: "", value: null}},
      {row: 1, col: 0, cell: {input: "", value: null}},
      {row: 1, col: 1, cell: {input: "", value: null}},
      {row: 1, col: 2, cell: {input: "", value: null, format: {align: "centerAcrossSelection"}}},
    ]);
  } finally {runtime.dispose();}
});

it("clips sparse layout traversal across storage bands and orders columns within rows", async () => {
  const runtime = new WorkbookRuntime({rows: 130, cols: 3}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 2, input: "first"}, {row: 63, col: 2, input: "edge"}, {row: 64, col: 1, input: "next"},
      {row: 64, col: 0, input: "left"}, {row: 129, col: 0, input: "last"},
    ]})).status).toBe("committed");
    const snapshot = runtime.snapshot();
    expect(differential(snapshot, {start: {row: 62, col: 0}, end: {row: 65, col: 2}})).toEqual([
      {row: 63, col: 2, hasValue: true}, {row: 64, col: 0, hasValue: true}, {row: 64, col: 1, hasValue: true},
    ]);
    expect(snapshot.cellLayoutFacts(sheetId, {start: {row: 62, col: 0}, end: {row: 65, col: 2}})).toHaveLength(3);
    expect(differential(snapshot, {start: {row: 0, col: 0}, end: {row: 129, col: 2}})).toEqual([
      {row: 0, col: 2, hasValue: true}, {row: 63, col: 2, hasValue: true}, {row: 64, col: 0, hasValue: true},
      {row: 64, col: 1, hasValue: true}, {row: 129, col: 0, hasValue: true},
    ]);
    expect(snapshot.cellLayoutFacts(sheetId, {start: {row: 0, col: 0}, end: {row: 129, col: 2}})).toHaveLength(5);
  } finally {runtime.dispose();}
});
