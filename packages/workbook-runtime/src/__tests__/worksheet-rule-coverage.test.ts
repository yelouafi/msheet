import {resolvedColorHex} from "@msheet/core/colors";
import {describe, expect, it} from "vitest";
import type {ConditionalFormatCondition, CellRange} from "@msheet/core/types";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "../index";

const sheetId = "sheet-1";
const area = (row: number, col: number, endRow = row, endCol = col): CellRange =>
  ({start: {row, col}, end: {row: endRow, col: endCol}});
const column = (col: number, endCol = col) => area(0, col, 1048575, endCol);
const literal: ConditionalFormatCondition = {type: "cellValue", operator: "greaterThan", value: 5};
const sheet = (runtime: WorkbookRuntime) => runtime.snapshot().document().sheets[sheetId];
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const outcome = await runtime.execute(command);
  expect(outcome.status, JSON.stringify(outcome)).toBe("committed");
  if (outcome.status !== "committed") throw Error(JSON.stringify(outcome));
  return outcome.commit.history;
}
async function cf(runtime: WorkbookRuntime, ranges = [column(2)], condition = literal) {
  return commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges, condition, format: {bold: true}}});
}

describe.each([undefined, 200000])("worksheet rule coverage with maxCellReads=%s", maxCellReads => {
  const options = {rows: 100, cols: 26, formulaFunctionPacks: FORMULA_FUNCTION_PACKS,
    ...(maxCellReads === undefined ? {} : {calculationLimits: {maxCellReads}})};
  const create = () => createWorkbookRuntime(options, () => {});
  function reload(runtime: WorkbookRuntime) {
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    const loaded = loadWorkbookRuntime(document, options, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {expect(loaded.runtime.snapshot().document()).toEqual(document);} finally {loaded.runtime.dispose();}
  }

  it("retains C:C after growth and formats C150", async () => {
    const runtime = create();
    try {
      await cf(runtime);
      await commit(runtime, {kind: "sheet.ensureGrid", sheetId, rows: 150, cols: 26});
      await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 149, col: 2, input: "9"}]});
      expect(runtime.snapshot().format(sheetId, {row: 149, col: 2}).format?.bold).toBe(true);
      expect(sheet(runtime).conditionalFormats?.map(rule => rule.ranges)).toEqual([[column(2)]]);
      reload(runtime);
    } finally {runtime.dispose();}
  });

  it.each([
    {operation: "insert" as const, index: 0, count: 1},
    {operation: "insert" as const, index: 49, count: 1},
    {operation: "delete" as const, index: 2, count: 2},
  ])("pins C:C under $operation at $index", async edit => {
    const runtime = create();
    try {
      await cf(runtime);
      await commit(runtime, {kind: "sheet.spliceAxis", sheetId, axis: "row", ...edit});
      expect(sheet(runtime).conditionalFormats?.map(rule => rule.ranges)).toEqual([[column(2)]]);
      reload(runtime);
    } finally {runtime.dispose();}
  });
});

describe.each([undefined, 200000])("worksheet rule operations maxCellReads=%s", maxCellReads => {
  const options = {rows: 100, cols: 26, formulaFunctionPacks: FORMULA_FUNCTION_PACKS,
    ...(maxCellReads === undefined ? {} : {calculationLimits: {maxCellReads}})};
  const create = () => createWorkbookRuntime(options, () => {});
  function reload(runtime: WorkbookRuntime) {
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    const loaded = loadWorkbookRuntime(document, options, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {expect(loaded.runtime.snapshot().document()).toEqual(document);} finally {loaded.runtime.dispose();}
  }
  it.each([
    {operation: "insert" as const, index: 0, count: 1, start: 11, formula: "=SUM(C12:C1048576)"},
    {operation: "delete" as const, index: 2, count: 2, start: 8, formula: "=SUM(C9:C1048576)"},
    {operation: "delete" as const, index: 0, count: 1, start: 9, formula: "=SUM(C10:C1048576)"},
  ])("agrees with the formula rewriter for edge coverage under $operation at $index", async ({start, formula, ...edit}) => {
    const runtime = create();
    try {
      await cf(runtime, [area(10, 2, 1048575, 2)]);
      await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 20, col: 0, input: "=SUM(C11:C1048576)"}]});
      await commit(runtime, {kind: "sheet.spliceAxis", sheetId, axis: "row", ...edit});
      expect(sheet(runtime).conditionalFormats?.map(rule => rule.ranges)).toEqual([[area(start, 2, 1048575, 2)]]);
      expect(sheet(runtime).cells.map(cell => cell.data.content)).toEqual([{kind: "formula", formula}]); reload(runtime);
    } finally {runtime.dispose();}
  });
  it("deletes C:C and reduces C:D to C:C when column C is deleted", async () => {
    const runtime = create();
    try {
      await cf(runtime); await cf(runtime, [column(2, 3)]);
      await commit(runtime, {kind: "sheet.spliceAxis", sheetId, axis: "column", operation: "delete", index: 2, count: 1});
      expect(sheet(runtime).conditionalFormats?.map(rule => ({id: rule.id, ranges: rule.ranges})))
        .toEqual([{id: "rule-2", ranges: [column(2)]}]); reload(runtime);
    } finally {runtime.dispose();}
  });
  it("clears C1:C10 and unions re-added coverage back to one C:C range", async () => {
    const runtime = create();
    try {
      await cf(runtime);
      await commit(runtime, {kind: "conditionalFormat.clearRanges", sheetId, ranges: [area(0, 2, 9, 2)]});
      expect(sheet(runtime).conditionalFormats?.map(rule => rule.ranges)).toEqual([[area(10, 2, 1048575, 2)]]);
      const rule = sheet(runtime).conditionalFormats![0];
      await commit(runtime, {kind: "conditionalFormat.update", sheetId, ruleId: rule.id,
        definition: {ranges: [...rule.ranges, area(0, 2, 9, 2)], condition: literal, format: {bold: true}}});
      expect(sheet(runtime).conditionalFormats?.map(rule => rule.ranges)).toEqual([[column(2)]]); reload(runtime);
    } finally {runtime.dispose();}
  });
  it.each(["finite cut", "whole cut", "whole copy", "sort"] as const)("uses worksheet rectangle algebra for %s", async operation => {
    const runtime = create();
    try {
      await cf(runtime);
      await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "2"}, {row: 1, col: 0, input: "1"}]});
      const original = sheet(runtime).conditionalFormats;
      if (operation === "sort") await commit(runtime, {kind: "range.sort", sheetId, range: area(0, 0, 9, 3),
        hasHeaders: false, keys: [{kind: "value", col: 0, order: "asc"}]});
      else if (operation === "whole copy") await commit(runtime, {kind: "range.paste",
        source: runtime.snapshot().captureRange(sheetId, column(2)), targetSheetId: sheetId, targetStart: {row: 0, col: 4}});
      else await commit(runtime, {kind: "range.move", sourceSheetId: sheetId,
        sourceRange: operation === "finite cut" ? area(0, 2, 4, 2) : column(2), targetSheetId: sheetId, targetStart: {row: 0, col: 4}});
      if (operation === "sort") expect(sheet(runtime).conditionalFormats).toBe(original);
      expect(sheet(runtime).conditionalFormats?.map(rule => rule.ranges)).toEqual(operation === "sort" ? [[column(2)]]
        : operation === "whole cut" ? [[column(4)]] : operation === "whole copy" ? [[column(2)], [column(4)]]
        : [[area(0, 4, 4, 4), area(5, 2, 1048575, 2)]]); reload(runtime);
    } finally {runtime.dispose();}
  });
  it("evaluates unbound ROW banding on empty grid row 98", async () => {
    const runtime = create();
    try {
      await cf(runtime, [area(0, 0, 1048575, 25)], {type: "formula", formula: "=MOD(ROW(),2)=0"});
      expect(sheet(runtime).cells).toEqual([]);
      expect(runtime.snapshot().format(sheetId, {row: 97, col: 0}).format?.bold).toBe(true);
      expect(runtime.snapshot().format(sheetId, {row: 98, col: 0}).format?.bold).toBeUndefined();
      expect(sheet(runtime).conditionalFormats).toHaveLength(1);
      expect(sheet(runtime).conditionalFormats![0].formulaBindings).toBeUndefined(); reload(runtime);
    } finally {runtime.dispose();}
  });
  it("preserves the C200 anchor when the first range clips out of the grid", async () => {
    const runtime = create();
    try {
      await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 3, input: "9"}]});
      const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
      document.sheets[sheetId].conditionalFormats = [{id: "anchor", priority: 0,
        ranges: [area(199, 2, 1048575, 2), area(0, 3, 4, 3)], condition: {type: "formula", formula: "=C200>0"}, format: {bold: true}}];
      const loaded = loadWorkbookRuntime(document, options, () => {});
      expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
      try {
        expect(loaded.runtime.snapshot().format(sheetId, {row: 0, col: 3}).format?.bold).toBe(true);
        expect(loaded.runtime.snapshot().format(sheetId, {row: 1, col: 3}).format?.bold).toBeUndefined();
        expect(sheet(loaded.runtime).conditionalFormats?.map(rule => rule.ranges)).toEqual([[area(199, 2, 1048575, 2), area(0, 3, 4, 3)]]); reload(loaded.runtime);
      } finally {loaded.runtime.dispose();}
    } finally {runtime.dispose();}
  });
  it("ignores whole coverage in used range and clips finite edge coverage", async () => {
    const runtime = create();
    try {
      await cf(runtime);
      await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "1"}]});
      expect(runtime.snapshot().usedRange(sheetId)).toEqual(area(0, 0));
      await cf(runtime, [area(10, 2, 1048575, 2), area(1999, 0, 1999, 16383)]);
      expect(runtime.snapshot().usedRange(sheetId)).toEqual(area(0, 0, 99, 2));
      expect([sheet(runtime).gridRows, sheet(runtime).gridCols]).toEqual([100, 26]);
    } finally {runtime.dispose();}
  });
  it("round trips whole, edge and beyond-grid coverage with exact undo and redo", async () => {
    const runtime = create();
    try {
      const before = runtime.snapshot().document();
      const history = await cf(runtime, [column(2), area(10, 4, 1048575, 4), area(1999, 0, 1999, 16383)]);
      const after = runtime.snapshot().document();
      expect(sheet(runtime).conditionalFormats?.map(rule => rule.ranges)).toEqual([[column(2), area(10, 4, 1048575, 4), area(1999, 0, 1999, 16383)]]); reload(runtime);
      expect((await runtime.restore(history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(before);
      expect((await runtime.restore(history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(after); reload(runtime);
    } finally {runtime.dispose();}
  });
  it("enforces whole-column DV after growth and clears all of D:D", async () => {
    const runtime = create();
    try {
      await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [column(3)],
        condition: {kind: "number", mode: "wholeNumber", operator: "greaterThan", operand: {kind: "literal", value: 0}},
        allowBlank: true, invalidBehavior: "reject"}});
      await commit(runtime, {kind: "sheet.ensureGrid", sheetId, rows: 150, cols: 26});
      const before = runtime.snapshot();
      expect(await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 149, col: 3, input: "1.5"}]}))
        .toMatchObject({status: "rejected", code: "dataValidation"});
      expect(runtime.snapshot()).toBe(before);
      expect(sheet(runtime).dataValidationRules?.map(rule => rule.ranges)).toEqual([[column(3)]]);
      await commit(runtime, {kind: "cells.clearAll", sheetId, ranges: [column(3)]});
      expect(sheet(runtime).dataValidationRules).toEqual([]); reload(runtime);
    } finally {runtime.dispose();}
  });
  it("clips checkbox DV selection to the grid and visible rows", async () => {
    const runtime = create();
    try {
      await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [column(3)],
        condition: {kind: "boolean"}, presentation: {kind: "checkbox"}, allowBlank: true, invalidBehavior: "reject"}});
      const found = runtime.snapshot().specialCellRanges(sheetId, [area(0, 0, 99, 25)], "dataValidation");
      expect(found).toEqual([area(0, 3, 99, 3)]);
      await commit(runtime, {kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 2, hidden: true}]});
      expect(runtime.snapshot().visibleRanges(sheetId, found)).toEqual([area(0, 3, 1, 3), area(3, 3, 99, 3)]);
      expect(runtime.snapshot().dataValidation(sheetId, {row: 99, col: 3})?.rule.presentation).toEqual({kind: "checkbox"});
      expect(() => runtime.snapshot().dataValidation(sheetId, {row: 100, col: 3})).toThrow();
      expect(sheet(runtime).dataValidationRules?.map(rule => rule.ranges)).toEqual([[column(3)]]); reload(runtime);
    } finally {runtime.dispose();}
  });
  it("commits eligible whole formula-instance moves and preserves the previous snapshot", async () => {
    const runtime = create();
    try {
      await cf(runtime, [column(2)], {type: "formula", formula: "=C1>5"});
      const before = runtime.snapshot();
      expect(await runtime.execute({kind: "range.move", sourceSheetId: sheetId, sourceRange: area(0, 2, 4, 2),
        targetSheetId: sheetId, targetStart: {row: 0, col: 4}})).toMatchObject({status: "committed"});
      expect(before.document().sheets[sheetId].conditionalFormats?.map(rule => rule.ranges)).toEqual([[column(2)]]);
      expect(sheet(runtime).conditionalFormats).toHaveLength(1);
      expect(sheet(runtime).conditionalFormats![0]).toMatchObject({ranges: [area(0, 4, 4, 4), area(5, 2, 1048575, 2)],
        formulaAnchor: {row: 0, col: 4}, condition: {type: "formula", formula: "=E1>5"}});
      expect(sheet(runtime).conditionalFormats![0].formulaBindings).toBeUndefined(); reload(runtime);
    } finally {runtime.dispose();}
  });
});

describe.each([undefined, 200000])("worksheet rule statistics maxCellReads=%s", maxCellReads => {
  it.each(["column", "row"] as const)("matches finite grid literals on a whole %s", async axis => {
    const options = {rows: 100, cols: 26, ...(maxCellReads === undefined ? {} : {calculationLimits: {maxCellReads}})};
    const at = (i: number) => axis === "column" ? {row: i, col: 2} : {row: 4, col: i};
    const whole = axis === "column" ? column(2) : area(4, 0, 4, 16383);
    const finite = axis === "column" ? area(0, 2, 99, 2) : area(4, 0, 4, 25);
    const cases: {condition: ConditionalFormatCondition; values: number[]; expected: unknown[]}[] = [
      {condition: {type: "rankedValues", direction: "top", mode: "count", value: 10},
        values: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12], expected: [false, false, true, true, true, true, true, true, true, true, true, true]},
      {condition: {type: "averageValues", operator: "aboveAverage"}, values: [1, 1, 3, 5], expected: [false, false, true, true]},
      {condition: {type: "duplicateValues", operator: "duplicate"}, values: [1, 1, 3, 5], expected: [true, true, false, false]},
      {condition: {type: "colorScale", minColor: "#ff0000", maxColor: "#00ff00"}, values: [0, 5, 10], expected: ["#ff0000", "#808000", "#00ff00"]},
      {condition: {type: "dataBar", color: "#0000ff"}, values: [0, 5, 10], expected: [0, 0.5, 1]},
    ];
    expect(cases).toHaveLength(5);
    for (const {condition, values, expected} of cases) {
      for (const range of [whole, finite]) {
        const runtime = createWorkbookRuntime(options, () => {});
        try {
          await commit(runtime, {kind: "cells.write", sheetId, writes: values.map((value, i) => ({...at(i), input: String(value)}))});
          await cf(runtime, [range], condition);
          const formats = values.map((_, i) => runtime.snapshot().format(sheetId, at(i)).format);
          const result = formats.map(format => condition.type === "colorScale" ? format?.bgColor && resolvedColorHex(format.bgColor)
            : condition.type === "dataBar" ? format?.dataBar?.ratio : format?.bold === true);
          expect(result).toEqual(expected);
          expect(sheet(runtime).conditionalFormats?.map(rule => rule.ranges)).toEqual([[range]]);
        } finally {runtime.dispose();}
      }
    }
  });
});

describe.each([undefined, 200000])("worksheet formula binding pins maxCellReads=%s", maxCellReads => {
  const options = {rows: 100, cols: 26, formulaFunctionPacks: FORMULA_FUNCTION_PACKS,
    ...(maxCellReads === undefined ? {} : {calculationLimits: {maxCellReads}})};
  it.each([
    {operation: "insert" as const, index: 0, count: 1},
    {operation: "insert" as const, index: 49, count: 1},
    {operation: "delete" as const, index: 0, count: 1},
    {operation: "delete" as const, index: 2, count: 2},
  ])("inherits neighboring formula bindings for $operation at $index", async edit => {
    const runtime = createWorkbookRuntime(options, () => {});
    try {
      await cf(runtime, [column(2)], {type: "formula", formula: "=C1>5"});
      await commit(runtime, {kind: "sheet.spliceAxis", sheetId, axis: "row", ...edit});
      expect(sheet(runtime).conditionalFormats?.map(rule => ({ranges: rule.ranges, anchor: rule.formulaAnchor, condition: rule.condition})))
        .toEqual([{ranges: [column(2)], anchor: {row: 0, col: 2}, condition: {type: "formula", formula: "=C1>5"}}]);
      await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 2, input: "9"}, {row: 99, col: 2, input: "9"}]});
      expect([0, 99].map(row => runtime.snapshot().format(sheetId, {row, col: 2}).format?.bold)).toEqual([true, true]);
      const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), options, () => {});
      expect(loaded.status).toBe("loaded");
      if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
      try {expect(loaded.runtime.snapshot().document()).toEqual(runtime.snapshot().document());} finally {loaded.runtime.dispose();}
    } finally {runtime.dispose();}
  });
});

it("keeps grid-sized coverage finite under a leading insertion and later growth", async () => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26}, () => {});
  try {
    await cf(runtime, [area(0, 2, 99, 2)]);
    await commit(runtime, {kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1});
    expect(sheet(runtime).conditionalFormats?.map(rule => rule.ranges)).toEqual([[area(1, 2, 100, 2)]]);
    await commit(runtime, {kind: "sheet.ensureGrid", sheetId, rows: 150, cols: 26});
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 149, col: 2, input: "9"}]});
    expect(runtime.snapshot().format(sheetId, {row: 149, col: 2}).format?.bold).toBeUndefined();
  } finally {runtime.dispose();}
});

it.each([
  {operation: "insert" as const, index: 0}, {operation: "insert" as const, index: 49},
  {operation: "delete" as const, index: 2},
])("pins whole CF and DV coverage within a cell-shift lane: $operation $index", async ({operation, index}) => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26, calculationLimits: {maxCellReads: 200000}}, () => {});
  try {
    await cf(runtime, [column(2, 3)]);
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [column(2, 3)],
      condition: {kind: "boolean"}, allowBlank: true, invalidBehavior: "warn"}});
    await commit(runtime, {kind: "range.shiftCells", sheetId, range: area(index, 2), axis: "row", operation});
    expect(sheet(runtime).conditionalFormats?.map(rule => rule.ranges)).toEqual([[column(2, 3)]]);
    expect(sheet(runtime).dataValidationRules?.map(rule => rule.ranges)).toEqual([[column(2, 3)]]);
    const loaded = loadWorkbookRuntime(runtime.snapshot().document(), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(runtime.snapshot().document()); loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("preserves worksheet CF/DV geometry through finite copy, fill and sheet duplication", async () => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26, calculationLimits: {maxCellReads: 200000}}, () => {});
  try {
    await cf(runtime);
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [column(2)],
      condition: {kind: "boolean"}, allowBlank: true, invalidBehavior: "warn"}});
    await commit(runtime, {kind: "range.copy", sourceSheetId: sheetId, sourceRange: area(0, 2, 4, 2),
      targetSheetId: sheetId, targetStart: {row: 0, col: 4}});
    expect(sheet(runtime).conditionalFormats?.map(rule => rule.ranges)).toEqual([[column(2)], [area(0, 4, 4, 4)]]);
    expect(sheet(runtime).dataValidationRules?.map(rule => rule.ranges)).toEqual([[column(2)], [area(0, 4, 4, 4)]]);
    await commit(runtime, {kind: "range.fill", sheetId, range: area(0, 2, 4, 2), options: {kind: "copy", direction: "down"}});
    expect(sheet(runtime).conditionalFormats?.map(rule => rule.ranges)).toEqual([
      [area(0, 2), area(5, 2, 1048575, 2)], [area(0, 4, 4, 4)], [area(1, 2, 4, 2)],
    ]);
    expect(sheet(runtime).dataValidationRules?.map(rule => rule.ranges)).toEqual([
      [area(0, 2), area(5, 2, 1048575, 2)], [area(0, 4, 4, 4)], [area(1, 2, 4, 2)],
    ]);
    await commit(runtime, {kind: "sheet.duplicate", sheetId, beforeSheetId: null});
    const document = runtime.snapshot().document();
    expect(document.sheetOrder).toEqual(["sheet-1", "sheet-2"]);
    expect(document.sheets["sheet-2"].conditionalFormats?.map(rule => rule.ranges)).toEqual(sheet(runtime).conditionalFormats?.map(rule => rule.ranges));
    expect(document.sheets["sheet-2"].dataValidationRules?.map(rule => rule.ranges)).toEqual(sheet(runtime).dataValidationRules?.map(rule => rule.ranges));
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(document); loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("round trips beyond-grid DV anchors and coverage and restores exact history", async () => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26}, () => {});
  try {
    const before = runtime.snapshot().document();
    const history = await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {
      ranges: [column(3), area(10, 4, 1048575, 4), area(1999, 0, 1999, 16383)],
      condition: {kind: "customFormula", formula: "=D200>0", formulaAnchor: {row: 199, col: 3}},
      allowBlank: true, invalidBehavior: "reject"}});
    const after = runtime.snapshot().document();
    expect(sheet(runtime).dataValidationRules?.map(rule => ({ranges: rule.ranges, condition: rule.condition}))).toEqual([{
      ranges: [column(3), area(10, 4, 1048575, 4), area(1999, 0, 1999, 16383)],
      condition: {kind: "customFormula", formula: "=D200>0", formulaAnchor: {row: 199, col: 3}},
    }]);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(after); loaded.runtime.dispose();}
    await runtime.restore(history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});


it("accepts canonical whole cell shifts and reads the bound whole runs", async () => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26}, () => {});
  try {
    await cf(runtime, [column(2)], {type: "formula", formula: "=C2>5"});
    const before = runtime.snapshot();
    const shifted = await runtime.execute({kind: "range.shiftCells", sheetId, range: area(1, 2), axis: "row", operation: "insert"});
    expect(shifted.status).toBe("committed");
    if (shifted.status !== "committed") throw Error(JSON.stringify(shifted));
    expect(sheet(runtime).conditionalFormats).toHaveLength(1);
    expect(sheet(runtime).conditionalFormats![0].ranges).toEqual([column(2)]);
    expect((await runtime.restore(shifted.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before.document());
    await commit(runtime, {kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 2, count: 2});
    expect(sheet(runtime).conditionalFormats).toHaveLength(1);
    // The non-self reference retains four canonical partitions, including a
    // whole-axis union, now read directly as compact runs.
    expect(sheet(runtime).conditionalFormats![0].formulaBindings).toHaveLength(1);
    expect(sheet(runtime).conditionalFormats![0].formulaBindings![0].bindings).toHaveLength(4);
    expect(runtime.snapshot().ruleFormulaRuns({sheetId, ruleId: "rule-1", family: "conditionalFormat", maxRuns: 4})).toHaveLength(4);
    expect(sheet(runtime).conditionalFormats![0].ranges).toEqual([column(2)]);
  } finally {runtime.dispose();}
});


it("copies the surviving donor formula into the pinned worksheet deletion tail", async () => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26, calculationLimits: {maxCellReads: 200000}}, () => {});
  try {
    await cf(runtime, [column(2)], {type: "formula", formula: "=C1>5"});
    await commit(runtime, {kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 2, count: 2});
    await commit(runtime, {kind: "sheet.ensureGrid", sheetId, rows: 1048576, cols: 26});
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 1048575, col: 2, input: "9"}]});
    expect(runtime.snapshot().format(sheetId, {row: 1048575, col: 2}).format?.bold).toBe(true);
    expect(sheet(runtime).conditionalFormats?.map(rule => rule.ranges)).toEqual([[column(2)]]);
    const loaded = loadWorkbookRuntime(runtime.snapshot().document(), {calculationLimits: {maxCellReads: 200000}}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {
      try {expect(loaded.runtime.snapshot().format(sheetId, {row: 1048575, col: 2}).format?.bold).toBe(true);}
      finally {loaded.runtime.dispose();}
    }
  } finally {runtime.dispose();}
});
