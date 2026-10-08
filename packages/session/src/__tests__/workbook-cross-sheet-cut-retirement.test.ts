import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {createWorkbookSession, type WorkbookSession} from "../runtime";
const source = "sheet-1", target = "sheet-2", origin = {row: 0, col: 0}, destination = {row: 2, col: 2};
async function setup() {
  const s = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  await s.createSheet("Sheet2"); s.activateSheet(source); return s;
}
async function pasteWithHistory(s: WorkbookSession) {
  const before = s.snapshot(); expect((await s.pasteClipboard()).status).toBe("committed");
  const after = s.snapshot(); expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
  expect(after.clipboardOverlayVisible).toBe(false); expect(after.clipboard).toBeNull();
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
  await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  return after.workbook;
}
it("moves values and list validation across sheets and consumes the cut with exact history", async () => {
  const s = await setup();
  try {
    await s.pasteText("42");
    expect((await s.execute({kind: "dataValidation.create", sheetId: source, definition: {ranges: [{start: origin, end: origin}], condition: {kind: "list", source: {kind: "literal", values: ["42"]}}, invalidBehavior: "reject", allowBlank: false}})).status).toBe("committed");
    expect(s.cutSelection().status).toBe("cut"); expect(s.snapshot().clipboardOverlayVisible).toBe(true);
    s.activateSheet(target); s.goTo("C3");
    const after = await pasteWithHistory(s);
    expect(after.cell(target, destination)?.value).toEqual({kind: "number", value: 42});
    expect(after.cell(source, origin)).toBeUndefined(); expect(after.dataValidation(source, origin)).toBeNull();
    expect(after.dataValidation(target, destination)?.rule).toMatchObject({condition: {kind: "list", source: {kind: "literal", values: ["42"]}}, invalidBehavior: "reject", allowBlank: false});
  } finally {s.dispose();}
});
it("rejects an invalid rich cut without publishing source or target changes", async () => {
  const s = await setup();
  try {
    await s.pasteText("Blocked");
    expect((await s.execute({kind: "cells.borders", sheetId: source, writes: [{...origin, side: "top", style: {color: "#7c3aed", lineStyle: "dashed", width: 2}}]})).status).toBe("committed");
    expect((await s.execute({kind: "conditionalFormat.create", sheetId: source, definition: {ranges: [{start: origin, end: origin}], condition: {type: "text", operator: "contains", value: "Blocked"}, format: {bgColor: "#ede9fe"}}})).status).toBe("committed");
    expect((await s.execute({kind: "dataValidation.create", sheetId: source, definition: {ranges: [{start: origin, end: origin}], condition: {kind: "list", source: {kind: "literal", values: ["Allowed"]}}, invalidBehavior: "reject", allowBlank: false}})).status).toBe("committed");
    expect(s.cutSelection().status).toBe("cut"); s.activateSheet(target); s.goTo("C3");
    const before = s.snapshot(), publications: unknown[] = [];
    const unsubscribe = s.subscribe(snapshot => publications.push(snapshot.workbook));
    try {expect(await s.pasteClipboard()).toMatchObject({status: "rejected", code: "dataValidation"});} finally {unsubscribe();}
    expect(publications.every(workbook => workbook === before.workbook)).toBe(true);
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(s.snapshot().history).toEqual(before.history); expect(s.snapshot().selection).toEqual(before.selection);
    expect(s.snapshot().clipboard).toBe(before.clipboard); expect(s.snapshot().clipboardOverlayVisible).toBe(true);
    expect(s.snapshot().workbook.cell(source, origin)?.input).toBe("Blocked"); expect(s.snapshot().workbook.cell(target, destination)).toBeUndefined();
  } finally {s.dispose();}
});
it("keeps local formula references on their source sheet during a cross-sheet cut", async () => {
  const s = await setup();
  try {
    expect((await s.execute({kind: "sheet.rename", sheetId: source, name: "Input Data"})).status).toBe("committed");
    expect((await s.execute({kind: "cells.write", sheetId: source, writes: [{...origin, input: "10"}, {row: 0, col: 1, input: "=A1+Sheet2!A1"}]})).status).toBe("committed");
    expect((await s.execute({kind: "cells.write", sheetId: target, writes: [{...origin, input: "100"}]})).status).toBe("committed");
    s.goTo("B1"); expect(s.cutSelection().status).toBe("cut"); s.activateSheet(target); s.goTo("B1");
    const after = await pasteWithHistory(s);
    expect(after.cell(target, {row: 0, col: 1})).toMatchObject({input: "='Input Data'!A1+Sheet2!A1", value: {kind: "number", value: 110}});
    expect(after.cell(source, {row: 0, col: 1})).toBeUndefined();
  } finally {s.dispose();}
});

it.each([false, true])("preserves validation reference ownership when moving its dependent or its precedent (precedent: %s)", async movePrecedent => {
  const s = await setup();
  try {
    expect((await s.execute({kind: "sheet.rename", sheetId: source, name: "Input Data"})).status).toBe("committed");
    expect((await s.execute({kind: "cells.write", sheetId: source, writes: [{...origin, input: "3"}, {row: 0, col: 1, input: "3"}]})).status).toBe("committed");
    expect((await s.execute({kind: "dataValidation.create", sheetId: source, definition: {ranges: [{start: origin, end: origin}], condition: {kind: "number", mode: "decimal", operator: "equal", operand: {kind: "formula", formula: "=B1"}, formulaAnchor: origin}, invalidBehavior: "reject", allowBlank: false}})).status).toBe("committed");
    s.goTo(movePrecedent ? "B1" : "A1"); expect(s.cutSelection().status).toBe("cut");
    s.activateSheet(target); s.goTo(movePrecedent ? "D1" : "C1");
    const after = await pasteWithHistory(s), owner = movePrecedent ? source : target, coord = movePrecedent ? origin : {row: 0, col: 2};
    expect(after.dataValidation(owner, coord)?.rule.condition).toMatchObject({operand: {kind: "formula", formula: movePrecedent ? "=Sheet2!D1" : "='Input Data'!B1"}, formulaAnchor: coord});
    expect(after.cell(target, {row: 0, col: movePrecedent ? 3 : 2})?.input).toBe("3");
    const beforeReject = s.snapshot();
    expect(await s.execute({kind: "cells.edit", sheetId: owner, ...coord, input: "2"})).toMatchObject({status: "rejected", code: "dataValidation"});
    expect(s.snapshot().workbook).toBe(beforeReject.workbook); expect(s.snapshot().history).toEqual(beforeReject.history);
  } finally {s.dispose();}
});

it.each([false, true])("rewrites internal and external formulas when moving a block (cross-sheet: %s)", async cross => {
  const s = await setup();
  try {
    expect((await s.execute({kind: "cells.write", sheetId: source, writes: [{...origin, input: "10"}, {row: 0, col: 1, input: "=A1*2"}, {row: 0, col: 5, input: "=B1"}]})).status).toBe("committed");
    s.goTo("A1:B1"); expect(s.cutSelection().status).toBe("cut");
    const destinationSheet = cross ? target : source;
    s.activateSheet(destinationSheet); s.goTo("C1");
    const after = await pasteWithHistory(s);
    expect(after.cell(source, origin)).toBeUndefined(); expect(after.cell(source, {row: 0, col: 1})).toBeUndefined();
    expect(after.cell(destinationSheet, {row: 0, col: 3})).toMatchObject({input: "=C1*2", value: {kind: "number", value: 20}});
    expect(after.cell(source, {row: 0, col: 5})).toMatchObject({input: cross ? "=Sheet2!D1" : "=D1", value: {kind: "number", value: 20}});
  } finally {s.dispose();}
});

it("keeps copied formulas relative to the destination while retaining source and clipboard", async () => {
  const s = await setup();
  try {
    expect((await s.execute({kind: "cells.write", sheetId: source, writes: [{...origin, input: "10"}, {row: 0, col: 1, input: "=A1"}]})).status).toBe("committed");
    expect((await s.execute({kind: "cells.write", sheetId: target, writes: [{...origin, input: "100"}]})).status).toBe("committed");
    s.goTo("B1"); expect(s.copySelection().status).toBe("copied"); s.activateSheet(target); s.goTo("B1");
    const before = s.snapshot(); expect((await s.pasteClipboard()).status).toBe("committed"); const after = s.snapshot();
    expect(after.workbook.cell(target, {row: 0, col: 1})).toMatchObject({input: "=A1", value: {kind: "number", value: 100}});
    expect(after.workbook.cell(source, {row: 0, col: 1})).toMatchObject({input: "=A1", value: {kind: "number", value: 10}});
    expect(after.clipboard).toBe(before.clipboard); expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {s.dispose();}
});
