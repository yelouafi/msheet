import {expect, it} from "vitest";
import {AxisSplice} from "../internal/axis-splice";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import {rewriteStructuralGeneratedFormulaReferences} from "../features/structural-generated-formula-references";
import {projectStructuralGeneratedReferenceRanges} from "../features/structural-generated-reference-ranges";
import {prepareStructuralChartReferences} from "../features/structural-chart-references";
import {prepareStructuralHyperlinks} from "../features/structural-hyperlinks";
import {CellEditor, readStoredCell} from "../internal/cell-store";
import type {AuthoredCell} from "../model/workbook";
import {ownData} from "../internal/owned-data";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
const budget = () => createCalculationBudget(resolveCalculationLimits());

it.each(["row", "col"] as const)("projects every explicit %s reference owner beyond the materialized extent", axis => {
  const splice = new AxisSplice("insert", 100, 4, 1);
  const source = axis === "row" ? {start: {row: 0, col: 0}, end: {row: 199, col: 0}} : {start: {row: 0, col: 0}, end: {row: 0, col: 199}};
  const expected = axis === "row" ? {start: {row: 0, col: 0}, end: {row: 200, col: 0}} : {start: {row: 0, col: 0}, end: {row: 0, col: 200}};
  const sourceCell = axis === "row" ? {row: 149, col: 0} : {row: 0, col: 149};
  const expectedCell = axis === "row" ? {row: 150, col: 0} : {row: 0, col: 150};
  const chart = ownData({c: {kind: "chart" as const, id: "c", name: "C", sheetId: "host", zIndex: 0,
    anchor: {cell: {row: 0, col: 0}, offsetX: 0, offsetY: 0, width: 100, height: 100}, chart: {
      source: {kind: "range" as const, sheetId: "data", range: source, orientation: "columns" as const},
      categorySource: {sheetId: "data", areas: [source]},
      titleOptions: {source: {sheetId: "data", cell: sourceCell}},
    }}});
  const projected = prepareStructuralChartReferences(chart, "data", axis, splice, budget());
  expect(Object.keys(projected)).toEqual(["c"]);
  expect(projected.c).toMatchObject({chart: {source: {range: expected}, categorySource: {range: expected}, titleOptions: {source: {cell: expectedCell}}}});
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(0, 0, {content: {kind: "literal", input: "Link", value: "Link"}, hyperlink: {kind: "range", sheetId: "data", range: source}});
  editor.set(0, 1, {content: {kind: "literal", input: "Areas", value: "Areas"}, hyperlink: {kind: "range", sheetId: "data", areas: [source]}});
  const links = prepareStructuralHyperlinks(editor.finish().cells, "data", axis, splice, budget());
  expect(links.changes).toHaveLength(2);
  expect(readStoredCell(links.cells, 0, 0)).toMatchObject({value: {hyperlink: {range: expected}}});
  expect(readStoredCell(links.cells, 0, 1)).toMatchObject({value: {hyperlink: {areas: [expected]}}});
  expect(projectStructuralGeneratedReferenceRanges(source, [], axis, splice, budget())).toEqual([expected]);
  expect(rewriteStructuralGeneratedFormulaReferences(axis === "row" ? "=SUM(Data!A1:A200)+Data!A150" : "=SUM(Data!A1:GR1)+Data!ET1", "Host", "Data", [], axis, splice, budget()))
    .toBe(axis === "row" ? "=SUM(Data!A1:A201)+Data!A151" : "=SUM(Data!A1:GS1)+Data!EU1");
});

it("retains beyond-grid named and cross-sheet references on native reload and continued edits", async () => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    for (const command of [
      {kind: "sheet.create" as const, name: "Summary"},
      {kind: "name.setFormula" as const, name: "Future", sheetId: "sheet-1", baseCell: {row: 0, col: 0}, refersTo: "=SUM(Sheet1!$A$1:$A$200)"},
      {kind: "cells.write" as const, sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "=SUM(Sheet1!A1:A200)"}, {row: 0, col: 1, input: "=Future"}]},
      {kind: "cells.write" as const, sheetId: "sheet-1", writes: [{row: 0, col: 3, input: "=SUM(A:A)"}]},
    ]) expect((await runtime.execute(command)).status).toBe("committed");
    // A whole column stays whole through row insertion, past the materialized grid.
    const wholeColumn = {kind: "number", value: 0};
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 3})?.value).toEqual(wholeColumn);
    expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "insert", index: 4, count: 1})).status).toBe("committed");
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 3})).toMatchObject({input: "=SUM(A:A)", value: wholeColumn});
    expect(Object.values(runtime.snapshot().document().namedRanges)).toHaveLength(1);
    expect(Object.values(runtime.snapshot().document().namedRanges)[0].refersTo).toBe("=SUM(Sheet1!$A$1:$A$201)");
    expect(runtime.snapshot().cell("sheet-2", {row: 0, col: 0})?.input).toBe("=SUM(Sheet1!A1:A201)");
    const loaded = loadWorkbookRuntime(runtime.snapshot().document(), {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      expect((await loaded.runtime.execute({kind: "sheet.ensureGrid", sheetId: "sheet-1", rows: 201, cols: 26})).status).toBe("committed");
      expect((await loaded.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 200, col: 0, input: "13"}]})).status).toBe("committed");
      expect(loaded.runtime.snapshot().cell("sheet-2", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 13});
      expect(loaded.runtime.snapshot().cell("sheet-2", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 13});
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("leaves partial lane reference clipping at the physical grid bound", async () => {
  const {CellShift} = await import("../internal/cell-shift");
  const {rewriteCellShiftFormulaReferences} = await import("../features/cell-shift-formula-references");
  expect(rewriteCellShiftFormulaReferences("=SUM(A1:A200)+A150", "Data", "Data", new CellShift("insert", "row", 100, 4, 1, 0, 0), budget()))
    .toBe("=SUM(A1:A100)+#REF!");
});
