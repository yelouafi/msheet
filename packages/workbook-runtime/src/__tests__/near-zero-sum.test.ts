import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACK} from "@msheet/formula-pack-aggregates";
import {FORMULA_FUNCTION_PACK as LOGICAL_PACK} from "@msheet/formula-pack-logical";
import {createWorkbookRuntime} from "../index";

const sheetId = "sheet-1";
it("publishes SUM's row-major last-step result through a real 2-D range", async () => {
  const runtime = createWorkbookRuntime({formulaFunctionPacks: [FORMULA_FUNCTION_PACK]}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 6, input: "0.5"}, {row: 0, col: 7, input: "-0.1"},
      {row: 1, col: 6, input: "-0.4"}, {row: 1, col: 7, input: "1E-20"},
      {row: 0, col: 0, input: "=SUM(G1:H2)"}, {row: 0, col: 1, input: "=A1*1"},
    ]})).status).toBe("committed");
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(6);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 1e-20});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 1e-20});
  } finally {runtime.dispose();}
});

it("publishes positive zero for a benchmark-shaped table total's visible last step", async () => {
  const runtime = createWorkbookRuntime({rows: 1024, cols: 8, formulaFunctionPacks: [FORMULA_FUNCTION_PACK]}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "col"},
      ...Array.from({length: 1000}, (_, index) => ({row: index + 1, col: 0, input: "0"})),
      {row: 1001, col: 0, input: "0.5"}, {row: 1002, col: 0, input: "-0.4"},
      {row: 1003, col: 0, input: "-0.1"}, {row: 1004, col: 0, input: "7"},
    ]})).status).toBe("committed");
    expect((await runtime.execute({kind: "table.create", sheetId, name: "Table", start: {row: 0, col: 0}, end: {row: 1004, col: 0}})).status).toBe("committed");
    expect((await runtime.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: true})).status).toBe("committed");
    expect(Object.keys(runtime.snapshot().tables)).toHaveLength(1);
    expect(runtime.snapshot().tables["table-1"].columns).toHaveLength(1);
    const columnId = runtime.snapshot().tables["table-1"].columns[0].id;
    expect((await runtime.execute({kind: "table.setColumnTotal", tableId: "table-1", columnId, total: {kind: "aggregate", function: "sum"}})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 1005, col: 0})?.value).toEqual({kind: "number", value: 7});
    // SUBTOTAL 109's exclusion and cancellation are inferred from its shared 9 path.
    expect((await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 1004, hidden: true}]})).status).toBe("committed");
    const total = runtime.snapshot().cell(sheetId, {row: 1005, col: 0});
    expect(total?.input).toBe("=SUBTOTAL(109,Table[col])");
    expect(total?.value).toEqual({kind: "number", value: 0});
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(1006);
    expect(runtime.snapshot().tables["table-1"].columns[0].total).toEqual({function: "sum"});
  } finally {runtime.dispose();}
});

it("snaps AGGREGATE option 6 after skipping a trailing error while option 4 propagates it", async () => {
  const runtime = createWorkbookRuntime({formulaFunctionPacks: [FORMULA_FUNCTION_PACK]}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      ...["0.5", "-0.4", "-0.1", "=#N/A"].map((input, row) => ({row, col: 0, input})),
      {row: 0, col: 2, input: "=AGGREGATE(9,6,A1:A4)"},
      {row: 1, col: 2, input: "=AGGREGATE(9,4,A1:A4)"},
    ]})).status).toBe("committed");
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(6);
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 0})?.value).toMatchObject({kind: "error", type: "#N/A"});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 2})?.value).toEqual({kind: "number", value: 0});
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 2})?.value).toMatchObject({kind: "error", type: "#N/A"});
  } finally {runtime.dispose();}
});

// SUBTOTAL 109's cancellation is inferred from its shared dispatch to code 9.
it("publishes SUBTOTAL 9 and 109 cancellation through a worksheet filter, undo and redo", async () => {
  const runtime = createWorkbookRuntime({formulaFunctionPacks: [FORMULA_FUNCTION_PACK]}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      ...["0.5", "-0.4", "-0.1", "7"].map((input, row) => ({row, col: 0, input})),
      {row: 0, col: 2, input: "=SUBTOTAL(9,A1:A4)"},
      {row: 1, col: 2, input: "=SUBTOTAL(109,A1:A4)"},
    ]})).status).toBe("committed");
    const before = runtime.snapshot().document();
    expect(before.sheets[sheetId].cells).toHaveLength(6);
    expect([0, 1].map(row => runtime.snapshot().cell(sheetId, {row, col: 2})?.value)).toEqual([
      {kind: "number", value: 7}, {kind: "number", value: 7},
    ]);
    const filtered = await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId},
      range: {start: {row: 0, col: 0}, end: {row: 3, col: 0}}, hasHeaders: false,
      criteria: {0: {type: "notEquals", value: 7}}});
    expect(filtered.status).toBe("committed");
    if (filtered.status !== "committed") throw Error("Expected filter history");
    const after = runtime.snapshot().document();
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({3: true});
    expect(runtime.snapshot().sheet(sheetId).hiddenRows).toEqual({});
    expect([0, 1].map(row => runtime.snapshot().cell(sheetId, {row, col: 2})?.value)).toEqual([
      {kind: "number", value: 0}, {kind: "number", value: 0},
    ]);
    expect((await runtime.restore(filtered.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before);
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({});
    expect([0, 1].map(row => runtime.snapshot().cell(sheetId, {row, col: 2})?.value)).toEqual([
      {kind: "number", value: 7}, {kind: "number", value: 7},
    ]);
    expect((await runtime.restore(filtered.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after);
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({3: true});
    expect([0, 1].map(row => runtime.snapshot().cell(sheetId, {row, col: 2})?.value)).toEqual([
      {kind: "number", value: 0}, {kind: "number", value: 0},
    ]);
  } finally {runtime.dispose();}
});

it("preserves union area order for SUM's last step", async () => {
  // Same-sheet union: the area order, not the cell positions, decides the last step.
  const runtime = createWorkbookRuntime({formulaFunctionPacks: [FORMULA_FUNCTION_PACK]}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      ...["0.5", "-0.4", "-0.1"].map((input, row) => ({row: row + 1, col: 0, input})),
      {row: 0, col: 2, input: "1E-20"},
      {row: 0, col: 4, input: "=SUM((A2:A4,C1))"},
      {row: 1, col: 4, input: "=SUM((C1,A2:A4))"},
    ]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.value).toEqual({kind: "number", value: -2.7745575615628914e-17});
    expect(Object.is((runtime.snapshot().cell(sheetId, {row: 1, col: 4})?.value as {value: number}).value, 0)).toBe(true);
  } finally {runtime.dispose();}
});

it("uses the spill's last numeric step including an appended zero", async () => {
  const runtime = createWorkbookRuntime({formulaFunctionPacks: [FORMULA_FUNCTION_PACK]}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 1, input: "={0.5;-0.4;-0.1}"}, {row: 0, col: 3, input: "=SUM(B1#)"},
    ]})).status).toBe("committed");
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(2);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.spill).toEqual({kind: "anchor", height: 3, width: 1});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.value).toEqual({kind: "number", value: 0});
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 1, input: "={0.5;-0.4;-0.1;0}"},
    ]})).status).toBe("committed");
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(2);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.spill).toEqual({kind: "anchor", height: 4, width: 1});
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 1})?.value).toEqual({kind: "number", value: 0});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.value).toEqual({kind: "number", value: -2.7755575615628914e-17});
  } finally {runtime.dispose();}
});

it("applies a CF rule containing intrinsic SUM cancellation", async () => {
  const runtime = createWorkbookRuntime({formulaFunctionPacks: [FORMULA_FUNCTION_PACK]}, () => {});
  const origin = {row: 0, col: 0};
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{...origin, input: "7"}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: origin, end: origin}], condition: {type: "formula", formula: "=SUM(0.5,-0.4,-0.1)=0"},
      format: {bold: true},
    }})).status).toBe("committed");
    expect(runtime.snapshot().document().sheets[sheetId].conditionalFormats).toHaveLength(1);
    expect(runtime.snapshot().format(sheetId, origin).format?.bold).toBe(true);
    expect(runtime.snapshot().cell(sheetId, origin)?.value).toEqual({kind: "number", value: 7});
  } finally {runtime.dispose();}
});

it("accepts a DV edit when its rule contains intrinsic SUM cancellation", async () => {
  const runtime = createWorkbookRuntime({formulaFunctionPacks: [FORMULA_FUNCTION_PACK]}, () => {});
  const origin = {row: 0, col: 0};
  try {
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: origin, end: origin}], allowBlank: false, invalidBehavior: "reject",
      condition: {kind: "customFormula", formula: "=SUM(0.5,-0.4,-0.1)=0", formulaAnchor: origin},
    }})).status).toBe("committed");
    expect(runtime.snapshot().document().sheets[sheetId].dataValidationRules).toHaveLength(1);
    expect((await runtime.execute({kind: "cells.edit", sheetId, ...origin, input: "7"})).status).toBe("committed");
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(1);
    expect(runtime.snapshot().cell(sheetId, origin)?.value).toEqual({kind: "number", value: 7});
  } finally {runtime.dispose();}
});

it("publishes intrinsic SUM cancellation inside a LAMBDA body", async () => {
  const runtime = createWorkbookRuntime({formulaFunctionPacks: [FORMULA_FUNCTION_PACK, LOGICAL_PACK]}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "=LAMBDA(x,SUM(x,-0.4,-0.1))(0.5)"},
    ]})).status).toBe("committed");
    expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(1);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 0});
  } finally {runtime.dispose();}
});
