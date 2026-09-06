import { expect, it, vi } from "vitest";
import { DEFAULT_WORKSHEET_PRINT_SETTINGS, normalizeWorksheetPrintSettings } from "@msheet/core/print-settings";
import { decodeDocumentPrintSettings } from "../features/document-print-settings";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const grid = {rows: 100, cols: 20}, range = {start: {row: 0, col: 0}, end: {row: 99, col: 19}};
const settings = () => ({...DEFAULT_WORKSHEET_PRINT_SETTINGS});
const decode = (input: unknown) => decodeDocumentPrintSettings(input, grid, budget());

it("round-trips normalized full print settings through JSON without dropping optional metadata", () => {
  const source = normalizeWorksheetPrintSettings({...settings(), orientation: "landscape", paperSize: {kind: "custom", widthMm: 210.25, heightMm: 297.5},
    margins: {kind: "custom", topMm: 0, leftMm: 10.25, rightMm: 12.5, bottomMm: 20}, scaling: {kind: "percentage", percentage: 87},
    printGridlines: true, printHeadings: true, printArea: [range], manualRowBreaks: [10, 20], manualColumnBreaks: [2, 5],
    repeatRows: {start: 0, end: 2}, repeatColumns: {start: 0, end: 0},
    headerFooter: {header: {left: {kind: "text", text: " Keep &P literally "}, center: {kind: "workbook-name"}, right: {kind: "date"}},
      footer: {left: {kind: "sheet-name"}, center: {kind: "page-number"}, right: {kind: "page-count"}}},
  }, grid);
  expect(decode(JSON.parse(JSON.stringify(source)))).toEqual(source);
});

it("retains defaults, all presets/scaling modes, text fields and explicit empty collections", () => {
  expect(decode(settings())).toEqual(settings());
  for (const id of ["letter", "legal", "tabloid", "a3", "a4", "a5"]) {
    expect(decode({...settings(), paperSize: {kind: "preset", id}}).paperSize).toEqual({kind: "preset", id});
  }
  for (const kind of ["actual", "fit-width", "fit-height", "fit-page"]) {
    expect(decode({...settings(), scaling: {kind}}).scaling).toEqual({kind});
  }
  const input = {...settings(), printArea: [], manualRowBreaks: [], headerFooter: {header: {left: {kind: "text", text: ""}, right: {kind: "time"}}, footer: {}}};
  expect(decode(input)).toEqual(input);
});

it.each([
  {orientation: "upsideDown"}, {printGridlines: undefined}, {paperSize: {kind: "preset", id: "a0"}},
  {paperSize: {kind: "preset", id: "a4", widthMm: 210}}, {paperSize: {kind: "custom", widthMm: 24, heightMm: 297}},
  {margins: {kind: "custom", topMm: -1, rightMm: 0, bottomMm: 0, leftMm: 0}},
  {scaling: {kind: "percentage", percentage: 12.5}}, {scaling: {kind: "percentage", percentage: 401}},
  {scaling: {kind: "fit-page", percentage: 100}}, {printArea: [{start: range.start, end: {row: 100, col: 0}}]},
  {manualRowBreaks: [0]}, {manualColumnBreaks: [20]}, {manualRowBreaks: [10, 10]},
  {repeatRows: {start: 3, end: 1}}, {headerFooter: {header: {left: {kind: "text", text: "x".repeat(501)}}}},
  {headerFooter: {footer: {center: {kind: "page-number", text: "lost"}}}},
].map(patch => ({patch})))("rejects malformed print metadata rather than normalizing it: $patch", ({patch}) => {
  expect(() => decode({...settings(), ...patch})).toThrow(TypeError);
});

it("owns nested geometry and rejects getters and exhausted sparse metadata budgets", () => {
  const input = {...settings(), printArea: [{start: {...range.start}, end: {...range.end}}], manualRowBreaks: [10]};
  const decoded = decode(input);
  input.printArea[0].end.row = 5; input.manualRowBreaks.push(20);
  expect(decoded.printArea?.[0].end.row).toBe(99); expect(decoded.manualRowBreaks).toEqual([10]);
  expect(Object.isFrozen(decoded.printArea?.[0])).toBe(true);
  const getter = vi.fn(() => "a4"), paperSize = {kind: "preset"};
  Object.defineProperty(paperSize, "id", {get: getter});
  expect(() => decode({...settings(), paperSize})).toThrow(TypeError);
  const printArea = [range]; Object.defineProperty(printArea, "0", {get: getter});
  expect(() => decode({...settings(), printArea})).toThrow(TypeError);
  expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentPrintSettings({...settings(), printArea: new Array(1000)}, grid, budget({maxMaterializedCells: 10}))).toThrow("maxMaterializedCells");
  const wide = {...settings(), printArea: [{start: range.start, end: {row: 999999999, col: 999999999}}]};
  expect(decodeDocumentPrintSettings(wide, {rows: 1000000000, cols: 1000000000}, budget({maxMaterializedCells: 1}))).toEqual(wide);
});
