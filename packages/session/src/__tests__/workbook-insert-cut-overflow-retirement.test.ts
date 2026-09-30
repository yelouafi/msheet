import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookSession} from "../runtime";
const cases = [
  {shift: "down", target: {row: 2, col: 3}, overflow: {row: 5, col: 3}},
  {shift: "right", target: {row: 3, col: 2}, overflow: {row: 3, col: 5}},
] as const;
const create = () => createWorkbookSession({rows: 6, cols: 6}, error => {throw error;});
async function reject(s: ReturnType<typeof create>, shift: "down" | "right") {
  const before = s.snapshot(), exported = s.exportClipboardDocuments(), publications: unknown[] = [];
  const stop = s.subscribe(snapshot => {if (snapshot.workbook !== before.workbook) publications.push(snapshot.workbook);});
  try {expect(await s.execute({kind: "session.insertCutCells", shift})).toMatchObject({status: "rejected", code: "invalidCellShift"});} finally {stop();}
  expect(s.snapshot()).toEqual(before); expect(s.snapshot().workbook).toBe(before.workbook);
  expect(s.snapshot().clipboard).toBe(before.clipboard); expect(s.snapshot().clipboard?.mode).toBe("cut"); expect(s.snapshot().clipboardOverlayVisible).toBe(true);
  expect(s.exportClipboardDocuments()).toEqual(exported); expect(publications).toEqual([]);
}
it.each(cases)("rejects original occupied overflow on cut insertion $shift", async ({shift, target, overflow}) => {
  const s = create(), source = "sheet-1";
  try {
    await s.execute({kind: "cells.write", sheetId: source, writes: [{row: 0, col: 0, input: "cut source"}]});
    await s.createSheet("Target"); const destination = s.snapshot().activeSheetId;
    await s.execute({kind: "cells.write", sheetId: destination, writes: [{...target, input: "target"}, {...overflow, input: "overflow"}]});
    s.selectCell(source, {row: 0, col: 0}); expect(s.cutSelection()).toMatchObject({status: "cut"}); s.selectCell(destination, target);
    await reject(s, shift);
    expect(s.snapshot().workbook.cell(source, {row: 0, col: 0})?.input).toBe("cut source");
    expect(s.snapshot().workbook.cell(destination, overflow)?.input).toBe("overflow");
    expect(s.snapshot().workbook.cell(destination, target)?.input).toBe("target");
  } finally {s.dispose();}
});
it.each(cases.flatMap(testCase => [false, true].map(cross => ({...testCase, cross}))))(
  "rejects original protected editable overflow on cut insertion $shift (cross-sheet: $cross)", async ({shift, target, overflow, cross}) => {
    const s = create(), source = "sheet-1";
    try {
      await s.execute({kind: "cells.write", sheetId: source, writes: [{row: 0, col: 0, input: "cut source"}]});
      if (cross) await s.createSheet("Target"); const destination = s.snapshot().activeSheetId;
      await s.execute({kind: "cells.write", sheetId: destination, writes: [{...target, input: "target lane"}]});
      expect(await s.execute({kind: "sheet.protect", sheetId: destination, definition: {
        permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, insertColumns: true, insertRows: true}, editableRanges: [{name: "Overflow input", ranges: [{start: overflow, end: overflow}], access: {kind: "open"}}],
      }})).toMatchObject({status: "committed"});
      expect(s.snapshot().workbook.cell(destination, overflow)).toBeUndefined();
      s.selectCell(source, {row: 0, col: 0}); expect(s.cutSelection()).toMatchObject({status: "cut"}); s.selectCell(destination, target);
      await reject(s, shift);
      expect(s.snapshot().workbook.cell(destination, target)?.input).toBe("target lane");
      expect(s.snapshot().workbook.cell(source, {row: 0, col: 0})?.input).toBe("cut source");
    } finally {s.dispose();}
  },
);
it.each(cases.flatMap(testCase => (["chart", "formulas"] as const).map(owner => ({...testCase, owner}))))(
  "preserves original external $owner referencing the blank $shift overflow edge", async ({shift, target, overflow, owner}) => {
    const s = create(), source = "sheet-1";
    try {
      await s.createSheet("Sheet2"); const destination = s.snapshot().activeSheetId;
      await s.createSheet("Sheet3"); const ownerSheet = s.snapshot().activeSheetId;
      if (owner === "chart") {
        const edgeCell = {sheetId: destination, cell: overflow}, edgeSource = {sheetId: destination, range: {start: overflow, end: overflow}};
        expect(await s.execute({kind: "chart.create", definition: {sheetId: ownerSheet, name: "Chart", zIndex: 0, anchor: {cell: {row: 0, col: 0}, offsetX: 12, offsetY: 12, width: 420, height: 260}, chart: {
          type: "bubble", titleOptions: {source: edgeCell}, axes: {primaryCategory: {title: {source: edgeCell}}, primaryValue: {title: {source: edgeCell}}, secondaryCategory: {title: {source: edgeCell}}, secondaryValue: {title: {source: edgeCell}}},
          source: {kind: "range", orientation: "columns", ...edgeSource}, categorySource: edgeSource,
          series: [{nameSource: edgeCell, valuesSource: edgeSource, xValuesSource: edgeSource, bubbleSizeSource: edgeSource}],
        }}})).toMatchObject({status: "committed"});
      } else {
        const formula = `=Sheet2!${shift === "down" ? "D6" : "F4"}`, at = {row: 1, col: 0}, numeric = {row: 2, col: 0};
        expect(await s.execute({kind: "workbook.batch", commands: [
          {kind: "cells.write", sheetId: ownerSheet, writes: [{row: 0, col: 0, input: formula}]},
          {kind: "conditionalFormat.create", sheetId: ownerSheet, definition: {ranges: [{start: at, end: at}], condition: {type: "formula", formula: `${formula}>0`}, format: {bold: true}}},
          {kind: "dataValidation.create", sheetId: ownerSheet, definition: {ranges: [{start: at, end: at}], condition: {kind: "customFormula", formula: `${formula}>0`, formulaAnchor: at}, allowBlank: true, invalidBehavior: "reject"}},
          {kind: "dataValidation.create", sheetId: ownerSheet, definition: {ranges: [{start: numeric, end: numeric}], condition: {kind: "number", mode: "wholeNumber", operator: "greaterThan", operand: {kind: "formula", formula}, formulaAnchor: numeric}, allowBlank: true, invalidBehavior: "reject"}},
          {kind: "name.setFormula", sheetId: ownerSheet, name: "OverflowOwner", refersTo: formula, baseCell: {row: 0, col: 0}},
          {kind: "cells.write", sheetId: destination, writes: [{...target, input: "target lane"}]},
        ]})).toMatchObject({status: "committed"});
      }
      expect(await s.execute({kind: "cells.write", sheetId: source, writes: [{row: 0, col: 0, input: "cut source"}]})).toMatchObject({status: "committed"});
      expect(s.snapshot().workbook.cell(destination, overflow)).toBeUndefined();
      s.selectCell(source, {row: 0, col: 0}); expect(s.cutSelection()).toMatchObject({status: "cut"}); s.selectCell(destination, target);
      await reject(s, shift);
    } finally {s.dispose();}
  },
);
