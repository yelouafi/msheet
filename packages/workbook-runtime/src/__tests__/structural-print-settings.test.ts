import { expect, it } from "vitest";
import type { WorksheetPrintSettings } from "@msheet/core/types";
import { ownData } from "../internal/owned-data";
import { AxisSplice } from "../internal/axis-splice";
import { prepareStructuralPrintSettings } from "../features/structural-print-settings";
import { decodeDocumentPrintSettings } from "../features/document-print-settings";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const settings = () => ownData<WorksheetPrintSettings>({orientation: "landscape", paperSize: {kind: "preset", id: "a4"},
  margins: {kind: "preset", id: "normal"}, scaling: {kind: "fit-page"}, printGridlines: true, printHeadings: false,
  printArea: [{start: {row: 0, col: 0}, end: {row: 5, col: 5}}], repeatRows: {start: 1, end: 2}, repeatColumns: {start: 1, end: 2},
  manualRowBreaks: [1, 2, 3, 6], manualColumnBreaks: [2, 4], headerFooter: {header: {center: {kind: "sheet-name"}}}});

it("shrinks areas, removes deleted titles and coalesces page breaks at the surviving boundary", () => {
  const current = settings();
  const result = prepareStructuralPrintSettings(current, "row", new AxisSplice("delete", 10, 1, 3), budget());
  expect(result).toMatchObject({printArea: [{start: {row: 0, col: 0}, end: {row: 2, col: 5}}], manualRowBreaks: [1, 3]});
  expect(result?.repeatRows).toBeUndefined();
  expect(result?.repeatColumns).toBe(current.repeatColumns);
  expect(result?.headerFooter).toBe(current.headerFooter);
  expect(decodeDocumentPrintSettings(result, {rows: 10, cols: 10}, budget())).toEqual(result);
  expect(current.repeatRows).toEqual({start: 1, end: 2});
});

it("expands column areas and titles and moves breaks without changing row metadata", () => {
  const current = settings();
  const result = prepareStructuralPrintSettings(current, "col", new AxisSplice("insert", 10, 2, 2), budget());
  expect(result).toMatchObject({printArea: [{end: {col: 7}}], repeatColumns: {start: 1, end: 4}, manualColumnBreaks: [4, 6]});
  expect(result?.manualRowBreaks).toBe(current.manualRowBreaks);
  expect(prepareStructuralPrintSettings(result, "col", new AxisSplice("delete", 10, 2, 2), budget())).toEqual(current);
});

it("coalesces deleted breaks within fixed bounds and drops zero breaks, preserves absent settings and bounds work", () => {
  const current = settings();
  expect(prepareStructuralPrintSettings(current, "row", new AxisSplice("delete", 10, 0, 7), budget())).toMatchObject({printArea: [], manualRowBreaks: []});
  expect(prepareStructuralPrintSettings(current, "row", new AxisSplice("delete", 10, 6, 4), budget())?.manualRowBreaks).toEqual([1, 2, 3, 6]);
  expect(prepareStructuralPrintSettings(undefined, "row", new AxisSplice("insert", 10, 0, 1), budget())).toBeUndefined();
  expect(prepareStructuralPrintSettings(current, "row", new AxisSplice("insert", 10, 9, 1), budget())).toBe(current);
  expect(() => prepareStructuralPrintSettings(current, "row", new AxisSplice("insert", 10, 0, 1), budget({maxCellReads: 1}))).toThrow("Calculation limit");
  expect(current.manualRowBreaks).toEqual([1, 2, 3, 6]);
});
