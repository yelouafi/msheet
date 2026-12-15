import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand, type WorkbookRangeCopySource} from "../index";
const origin = {row: 0, col: 0}, target = {row: 4, col: 4}, sourceRange = {start: origin, end: origin}, targetRange = {start: target, end: target};
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result)); return result.commit;
}
async function rules(runtime: WorkbookRuntime, sheetId: string, formula: string) {
  await commit(runtime, {kind: "workbook.batch", commands: [
    {kind: "conditionalFormat.create", sheetId, definition: {ranges: [sourceRange], condition: {type: "formula", formula: `${formula}>0`}, format: {bold: true}}},
    {kind: "dataValidation.create", sheetId, definition: {ranges: [sourceRange], condition: {kind: "customFormula", formula: `${formula}>0`, formulaAnchor: origin}, invalidBehavior: "allow", allowBlank: true}},
  ]});
}
function expectRules(runtime: WorkbookRuntime, sheetId: string, formula: string) {
  const sheet = runtime.snapshot().document().sheets[sheetId];
  expect(sheet.conditionalFormats).toEqual(expect.arrayContaining([expect.objectContaining({ranges: [targetRange], condition: {type: "formula", formula: `${formula}>0`}, format: {bold: true}})]));
  expect(sheet.dataValidationRules).toEqual(expect.arrayContaining([expect.objectContaining({ranges: [targetRange], condition: expect.objectContaining({kind: "customFormula", formula: `${formula}>0`})})]));
}
async function place(runtime: WorkbookRuntime, source: WorkbookRangeCopySource, targetSheetId: string, shift: "down" | "right") {
  const before = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
  const result = await commit(runtime, {kind: "range.paste", source, targetSheetId, targetStart: target, targetPlacement: {kind: "insertCells", shift}});
  stop(); expect(notify).toHaveBeenCalledTimes(1);
  const after = runtime.snapshot().document();
  await runtime.restore(result.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  await runtime.restore(result.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
  expect(loaded.status, JSON.stringify(loaded)).toBe("loaded");
  if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(after); loaded.runtime.dispose();}
}
it.each([
  {scope: "same", shift: "down", structuralRef: "E6", placedFormula: "=F5+I10"},
  {scope: "same", shift: "right", structuralRef: "F5", placedFormula: "=F5+J9"},
  {scope: "cross", shift: "down", structuralRef: "E6", placedFormula: "=F5+Report!I10"},
  {scope: "cross", shift: "right", structuralRef: "F5", placedFormula: "=F5+Report!J9"},
] as const)("$scope-sheet $shift structurally adjusts detached references before relative placement", async ({scope, shift, structuralRef, placedFormula}) => {
  const runtime = createWorkbookRuntime({rows: 12, cols: 12}, () => {}), sourceSheetId = "sheet-1", targetSheetId = scope === "same" ? sourceSheetId : "sheet-2";
  try {
    await commit(runtime, {kind: "sheet.rename", sheetId: sourceSheetId, name: scope === "same" ? "Report" : "Inputs"});
    if (scope === "cross") await commit(runtime, {kind: "sheet.create", name: "Report"});
    const targetQualifier = scope === "cross" ? "Report!" : "", sourceFormula = `=B1+${targetQualifier}E5`;
    await commit(runtime, {kind: "cells.write", sheetId: sourceSheetId, writes: [{...origin, input: sourceFormula}]});
    await commit(runtime, {kind: "cells.annotate", sheetId: sourceSheetId, writes: [{...origin, hyperlink: {kind: "range", sheetId: targetSheetId, range: targetRange}}]});
    await rules(runtime, sourceSheetId, sourceFormula);
    const source = runtime.snapshot().captureRange(sourceSheetId, sourceRange);
    await place(runtime, source, targetSheetId, shift);
    const next = shift === "down" ? {row: 5, col: 4} : {row: 4, col: 5};
    expect(runtime.snapshot().cell(targetSheetId, target)).toMatchObject({input: placedFormula, hyperlink: {kind: "range", sheetId: targetSheetId, range: {start: next, end: next}}});
    expect(runtime.snapshot().cell(sourceSheetId, origin)?.input).toBe(`=B1+${targetQualifier}${structuralRef}`);
    expectRules(runtime, targetSheetId, placedFormula);
  } finally {runtime.dispose();}
});
it.each([{scope: "same", placedFormula: "='Renamed Origin'!I10"}, {scope: "cross", placedFormula: "='Renamed Origin'!I9"}] as const)(
  "renames quoted explicit qualifiers before $scope-sheet structural and relative translation", async ({scope, placedFormula}) => {
  const runtime = createWorkbookRuntime({rows: 12, cols: 12}, () => {}), sourceSheetId = "sheet-1", targetSheetId = scope === "same" ? sourceSheetId : "sheet-2";
  try {
    await commit(runtime, {kind: "sheet.rename", sheetId: sourceSheetId, name: "Copy Origin"});
    if (scope === "cross") await commit(runtime, {kind: "sheet.create", name: "Report"});
    const formula = "='Copy Origin'!E5";
    await commit(runtime, {kind: "cells.write", sheetId: sourceSheetId, writes: [{...origin, input: formula}]});
    await rules(runtime, sourceSheetId, formula);
    const source = runtime.snapshot().captureRange(sourceSheetId, sourceRange);
    await commit(runtime, {kind: "sheet.rename", sheetId: sourceSheetId, name: "Renamed Origin"});
    await place(runtime, source, targetSheetId, "down");
    expect(runtime.snapshot().cell(targetSheetId, target)?.input).toBe(placedFormula);
    expectRules(runtime, targetSheetId, placedFormula);
    expect(runtime.snapshot().cell(sourceSheetId, origin)?.input).toBe(scope === "same" ? "='Renamed Origin'!E6" : "='Renamed Origin'!E5");
  } finally {runtime.dispose();}
});
it.each([
  {scope: "same", shift: "down", nextSource: {row: 5, col: 4}}, {scope: "same", shift: "right", nextSource: {row: 4, col: 5}},
  {scope: "cross", shift: "down", nextSource: {row: 5, col: 4}}, {scope: "cross", shift: "right", nextSource: {row: 4, col: 5}},
] as const)("$scope-sheet $shift structurally adjusts a detached DV range-list source", async ({scope, shift, nextSource}) => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {}), sourceSheetId = "sheet-1", targetSheetId = scope === "same" ? sourceSheetId : "sheet-2";
  try {
    await commit(runtime, {kind: "sheet.rename", sheetId: sourceSheetId, name: scope === "same" ? "Target" : "Origin"});
    if (scope === "cross") await commit(runtime, {kind: "sheet.create", name: "Target"});
    await commit(runtime, {kind: "cells.write", sheetId: sourceSheetId, writes: [{...origin, input: "Allowed"}]});
    await commit(runtime, {kind: "cells.write", sheetId: targetSheetId, writes: [{...target, input: "Allowed"}]});
    await commit(runtime, {kind: "dataValidation.create", sheetId: sourceSheetId, definition: {ranges: [sourceRange], condition: {kind: "list", source: {kind: "reference", formula: "=Target!$E$5:$E$5"}, formulaAnchor: {row: 0, col: 0}}, invalidBehavior: "allow", allowBlank: true}});
    const source = runtime.snapshot().captureRange(sourceSheetId, sourceRange);
    await place(runtime, source, targetSheetId, shift);
    expect(runtime.snapshot().document().sheets[targetSheetId].dataValidationRules).toEqual(expect.arrayContaining([expect.objectContaining({condition: {kind: "list", source: {kind: "reference", formula: shift === "down" ? "=Target!$E$6:$E$6" : "=Target!$F$5:$F$5"}, formulaAnchor: {row: 4, col: 4}}})]));
    expect(runtime.snapshot().cell(targetSheetId, nextSource)?.input).toBe("Allowed");
  } finally {runtime.dispose();}
});
