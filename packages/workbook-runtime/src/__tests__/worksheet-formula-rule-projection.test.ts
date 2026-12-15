import {describe, expect, it} from "vitest";
import type {CellRange} from "@msheet/core/types";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "../index";

const sheetId = "sheet-1";
const area = (row: number, col: number, endRow = row, endCol = col): CellRange =>
  ({start: {row, col}, end: {row: endRow, col: endCol}});
const column = area(0, 2, 1048575, 2), row = area(4, 0, 4, 16383);
const edits = [
  {name: "delete then delete", steps: [{operation: "delete", index: 2}, {operation: "delete", index: 2}]},
  {name: "insert at zero twice", steps: [{operation: "insert", index: 0}, {operation: "insert", index: 0}]},
  {name: "insert at 49 then zero", steps: [{operation: "insert", index: 49}, {operation: "insert", index: 0}]},
  {name: "insert at 50 then zero", steps: [{operation: "insert", index: 50}, {operation: "insert", index: 0}]},
  {name: "insert at 50 then delete zero", steps: [{operation: "insert", index: 50}, {operation: "delete", index: 0}]},
] as const;
const sheet = (runtime: WorkbookRuntime) => runtime.snapshot().document().sheets[sheetId];
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  return result.commit.history;
}

describe.each([undefined, 200000])("logical formula rule projection maxCellReads=%s", maxCellReads => {
  const options = {rows: 100, cols: 100, formulaFunctionPacks: FORMULA_FUNCTION_PACKS,
    ...(maxCellReads === undefined ? {} : {calculationLimits: {maxCellReads}})};
  const create = () => createWorkbookRuntime(options, () => {});
  function reload(runtime: WorkbookRuntime) {
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    const loaded = loadWorkbookRuntime(document, options, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {expect(loaded.runtime.snapshot().document()).toEqual(document);} finally {loaded.runtime.dispose();}
  }
  async function rules(runtime: WorkbookRuntime, axis: "row" | "column") {
    const ranges = [axis === "row" ? column : row], formula = axis === "row" ? "=C1>5" : "=A5>5";
    await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges,
      condition: {type: "formula", formula}, format: {bold: true}}});
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges,
      condition: {kind: "customFormula", formula, formulaAnchor: ranges[0].start}, allowBlank: true, invalidBehavior: "reject"}});
  }
  function coverage(runtime: WorkbookRuntime, axis: "row" | "column") {
    const range = axis === "row" ? column : row, formula = axis === "row" ? "=C1>5" : "=A5>5";
    expect(sheet(runtime).conditionalFormats?.map(rule => ({ranges: rule.ranges, condition: rule.condition})))
      .toEqual([{ranges: [range], condition: {type: "formula", formula}}]);
    expect(sheet(runtime).dataValidationRules?.map(rule => ({ranges: rule.ranges, condition: rule.condition})))
      .toEqual([{ranges: [range], condition: {kind: "customFormula", formula, formulaAnchor: range.start}}]);
  }
  async function evaluation(runtime: WorkbookRuntime, axis: "row" | "column") {
    const at = (index: number) => axis === "row" ? {row: index, col: 2} : {row: 4, col: index};
    await commit(runtime, {kind: "cells.write", sheetId, writes: [0, 99].map(index => ({...at(index), input: "9"}))});
    expect([0, 99].map(index => runtime.snapshot().format(sheetId, at(index)).format?.bold)).toEqual([true, true]);
    const before = runtime.snapshot();
    expect(await runtime.execute({kind: "cells.write", sheetId, writes: [{...at(0), input: "1"}]}))
      .toMatchObject({status: "rejected", code: "dataValidation"});
    expect(runtime.snapshot()).toBe(before);
  }
  describe.each(["row", "column"] as const)("%s splices", axis => {
    it.each(edits)("pins the logical CF and custom DV rule through $name", async ({steps}) => {
      const runtime = create();
      try {
        await rules(runtime, axis);
        for (const step of steps) {
          await commit(runtime, {kind: "sheet.spliceAxis", sheetId, axis, ...step, count: 1});
          coverage(runtime, axis);
        }
        await evaluation(runtime, axis); reload(runtime);
      } finally {runtime.dispose();}
    });
    it("pins twenty single deletions with exact native reload and undo/redo", async () => {
      const runtime = create();
      try {
        await rules(runtime, axis);
        for (let index = 0; index < 20; index++) {
          const before = runtime.snapshot().document();
          const history = await commit(runtime, {kind: "sheet.spliceAxis", sheetId, axis, operation: "delete", index: 30, count: 1});
          coverage(runtime, axis); reload(runtime);
          const after = runtime.snapshot().document();
          expect((await runtime.restore(history, "undo")).status).toBe("committed");
          expect(runtime.snapshot().document()).toEqual(before);
          expect((await runtime.restore(history, "redo")).status).toBe("committed");
          expect(runtime.snapshot().document()).toEqual(after);
        }
        await evaluation(runtime, axis);
      } finally {runtime.dispose();}
    });
  });
  it("pins edge formula coverage through a sequence and agrees with cell formula rewriting", async () => {
    const runtime = create();
    try {
      await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [area(10, 2, 1048575, 2)],
        condition: {type: "formula", formula: "=C11>7"}, format: {bold: true}}});
      await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [area(0, 4, 1048575, 4)],
        condition: {type: "formula", formula: "=SUM($F$11:$F$1048576)>0"}, format: {italic: true}}});
      await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [area(10, 2, 1048575, 2)],
        condition: {kind: "customFormula", formula: "=C11>7", formulaAnchor: {row: 10, col: 2}}, allowBlank: true, invalidBehavior: "reject"}});
      await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 90, col: 2, input: "9"},
        {row: 90, col: 5, input: "1"}, {row: 90, col: 0, input: "=SUM(C11:C1048576)"}]});
      const sequence = [
        {operation: "insert" as const, index: 0, count: 1, start: 11, formula: "=C12>7", sum: "=SUM(C12:C1048576)", absolute: "=SUM($F$12:$F$1048576)>0"},
        {operation: "delete" as const, index: 2, count: 2, start: 9, formula: "=C10>7", sum: "=SUM(C10:C1048576)", absolute: "=SUM($F$10:$F$1048576)>0"},
        {operation: "delete" as const, index: 0, count: 1, start: 8, formula: "=C9>7", sum: "=SUM(C9:C1048576)", absolute: "=SUM($F$9:$F$1048576)>0"},
      ];
      expect(sequence).toHaveLength(3);
      for (const {start, formula, sum, absolute, ...edit} of sequence) {
        await commit(runtime, {kind: "sheet.spliceAxis", sheetId, axis: "row", ...edit});
        expect(sheet(runtime).conditionalFormats?.map(rule => ({ranges: rule.ranges, condition: rule.condition})))
          .toEqual([{ranges: [area(start, 2, 1048575, 2)], condition: {type: "formula", formula}},
            {ranges: [area(0, 4, 1048575, 4)], condition: {type: "formula", formula: absolute}}]);
        expect(sheet(runtime).dataValidationRules?.map(rule => ({ranges: rule.ranges, condition: rule.condition})))
          .toEqual([{ranges: [area(start, 2, 1048575, 2)], condition: {kind: "customFormula", formula, formulaAnchor: {row: start, col: 2}}}]);
        expect(sheet(runtime).cells.filter(cell => cell.col === 0).map(cell => cell.data.content)).toEqual([{kind: "formula", formula: sum}]);
        reload(runtime);
      }
      for (let i = 0; i < 20; i++) await commit(runtime, {kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 30, count: 1});
      expect(sheet(runtime).conditionalFormats?.map(rule => rule.ranges)).toEqual([[area(8, 2, 1048575, 2)], [area(0, 4, 1048575, 4)]]);
      expect(sheet(runtime).dataValidationRules?.map(rule => rule.ranges)).toEqual([[area(8, 2, 1048575, 2)]]);
      expect(runtime.snapshot().format(sheetId, {row: 68, col: 2}).format?.bold).toBe(true);
      expect(runtime.snapshot().format(sheetId, {row: 0, col: 4}).format?.italic).toBe(true);
      await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 8, col: 2, input: "9"}]});
      expect(runtime.snapshot().format(sheetId, {row: 8, col: 2}).format?.bold).toBe(true);
      expect(await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 8, col: 2, input: "1"}]}))
        .toMatchObject({status: "rejected", code: "dataValidation"});
      reload(runtime);
    } finally {runtime.dispose();}
  });
});

it("pins single-cell edge rule coverage while a last-cell formula reference stays a point", async () => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26}, () => {});
  try {
    await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [area(1048575, 2)],
      condition: {type: "cellValue", operator: "greaterThan", value: 5}, format: {bold: true}}});
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=C1048576"}]});
    await commit(runtime, {kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 2, count: 1});
    expect(sheet(runtime).conditionalFormats?.map(rule => rule.ranges)).toEqual([[area(1048574, 2, 1048575, 2)]]);
    expect(sheet(runtime).cells.map(cell => cell.data.content)).toEqual([{kind: "formula", formula: "=C1048575"}]);
  } finally {runtime.dispose();}
});
