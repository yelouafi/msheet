import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
const sheetId = "sheet-1";
const create = () => createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
type Session = ReturnType<typeof create>;
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const rule = (s: Session, row: number, col: number) => s.snapshot().workbook.dataValidation(sheetId, {row, col})?.rule;
const cell = (s: Session, row: number, col: number) => s.snapshot().workbook.cell(sheetId, {row, col});
const write = (s: Session, row: number, col: number, input: string) => s.execute({kind: "cells.write", sheetId, writes: [{row, col, input}]});
const special = (s: Session, mode: "validation" | "formats" | "values") => s.pasteSpecial({mode, operation: "none", transpose: false, skipBlanks: false});
async function list(s: Session, ranges: ReturnType<typeof range>[], values: string[], invalidBehavior: "reject" | "warn" = "reject") {
  expect(await s.execute({kind: "dataValidation.create", sheetId, definition: {ranges, condition: {kind: "list", source: {kind: "literal", values}}, invalidBehavior, allowBlank: false}})).toMatchObject({status: "committed"});
}
async function history(s: Session, before: ReturnType<Session["snapshot"]>) {
  const after = s.snapshot(); expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
  await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
}
it("copies validation alone while formats and rejected values retain the original Keep rule", async () => {
  const s = create();
  try {
    await write(s, 0, 0, "Allowed"); await list(s, [range(0, 0)], ["Allowed"]); s.goTo("A1"); s.copySelection();
    await write(s, 3, 3, "Keep"); s.goTo("D4"); const before = s.snapshot();
    expect(await special(s, "validation")).toMatchObject({status: "committed"});
    expect(cell(s, 3, 3)?.input).toBe("Keep");
    expect(rule(s, 3, 3)?.condition).toEqual({kind: "list", source: {kind: "literal", values: ["Allowed"]}});
    await history(s, before);
    await s.execute({kind: "dataValidation.clearRanges", sheetId, ranges: [range(3, 3)]}); await list(s, [range(3, 3)], ["Keep"]);
    expect((await special(s, "formats")).status).not.toBe("rejected");
    expect(rule(s, 3, 3)?.condition).toEqual({kind: "list", source: {kind: "literal", values: ["Keep"]}});
    const guarded = s.snapshot(); expect(await special(s, "values")).toMatchObject({status: "rejected", code: "dataValidation"});
    expect(cell(s, 3, 3)?.input).toBe("Keep"); expect(s.snapshot().workbook).toBe(guarded.workbook); expect(s.snapshot().history).toEqual(guarded.history);
  } finally {s.dispose();}
});
it("clears the original Restricted validation when pasting unvalidated Free content", async () => {
  const s = create();
  try {
    await write(s, 0, 0, "Free"); s.goTo("A1"); s.copySelection();
    await write(s, 2, 2, "Restricted"); await list(s, [range(2, 2)], ["Restricted"]); s.goTo("C3"); const before = s.snapshot();
    expect(await s.pasteClipboard()).toMatchObject({status: "committed"});
    expect(cell(s, 2, 2)?.input).toBe("Free"); expect(rule(s, 2, 2)).toBeUndefined(); await history(s, before);
  } finally {s.dispose();}
});
it("tiles original Open/Closed list validation with its absolute F1:F2 source", async () => {
  const s = create();
  try {
    await write(s, 0, 5, "Open"); await write(s, 1, 5, "Closed");
    const source = {kind: "range" as const, sheetId, range: range(0, 5, 1, 5)};
    await s.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range(0, 0)], condition: {kind: "list", source}, invalidBehavior: "reject", allowBlank: true}});
    s.goTo("A1"); s.copySelection(); s.goTo("C3:D4"); const before = s.snapshot();
    expect(await special(s, "validation")).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.sheet(sheetId).dataValidationRules).toHaveLength(2);
    expect(rule(s, 3, 3)?.ranges).toEqual([range(2, 2, 3, 3)]);
    for (let row = 2; row <= 3; row++) for (let col = 2; col <= 3; col++) expect(rule(s, row, col)?.condition).toEqual({kind: "list", source});
    await history(s, before);
  } finally {s.dispose();}
});
it("moves the original nonblank Allowed rule without rejecting source clearance", async () => {
  const s = create();
  try {
    await s.pasteText("Allowed\nAllowed"); await list(s, [range(0, 0, 1)], ["Allowed"]);
    s.goTo("A1"); s.cutSelection(); s.goTo("C3"); const before = s.snapshot();
    expect(await s.pasteClipboard()).toMatchObject({status: "committed"});
    expect(cell(s, 0, 0)).toBeUndefined(); expect(rule(s, 0, 0)).toBeUndefined(); expect(rule(s, 1, 0)).toBeDefined();
    expect(cell(s, 2, 2)?.input).toBe("Allowed"); expect(rule(s, 2, 2)?.condition).toEqual({kind: "list", source: {kind: "literal", values: ["Allowed"]}});
    await history(s, before);
  } finally {s.dispose();}
});
it.each(["reject", "warn"] as const)("moves original overlapping One/Two cells without transient %s validation feedback", async invalidBehavior => {
  const s = create();
  try {
    await s.pasteText("One\nTwo"); await list(s, [range(0, 0, 1)], ["One", "Two"], invalidBehavior);
    s.goTo("A1:A2"); s.cutSelection(); s.goTo("A2"); const before = s.snapshot();
    expect(await s.pasteClipboard()).toMatchObject({status: "committed"});
    expect(cell(s, 0, 0)).toBeUndefined(); expect(cell(s, 1, 0)?.input).toBe("One"); expect(cell(s, 2, 0)?.input).toBe("Two");
    expect(rule(s, 0, 0)).toBeUndefined(); expect(rule(s, 1, 0)).toBeDefined(); expect(rule(s, 2, 0)).toBeDefined();
    expect(s.snapshot().validationFeedback).toBeNull(); await history(s, before);
  } finally {s.dispose();}
});
it("rolls back original formula paste including validation, conditional formats, borders and history", async () => {
  const s = create();
  try {
    await s.pasteText("1\t=A1");
    await s.execute({kind: "cells.borders", sheetId, writes: [{row: 0, col: 1, side: "top", style: {color: "#16a34a", lineStyle: "dashed", width: 2}}]});
    await s.execute({kind: "conditionalFormat.create", sheetId, definition: {ranges: [range(0, 1)], condition: {type: "formula", formula: "=B1>0"}, format: {bgColor: "#dcfce7"}}});
    await s.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range(0, 1)], condition: {kind: "number", mode: "decimal", operator: "greaterThan", operand: {kind: "literal", value: 0}}, invalidBehavior: "reject", allowBlank: false}});
    s.goTo("B1"); s.copySelection(); await write(s, 0, 2, "-1"); await write(s, 0, 3, "Keep");
    await s.execute({kind: "cells.borders", sheetId, writes: [{row: 0, col: 3, side: "top", style: {color: "#dc2626", lineStyle: "solid", width: 1}}]});
    await s.execute({kind: "conditionalFormat.create", sheetId, definition: {ranges: [range(0, 3)], condition: {type: "text", operator: "contains", value: "Keep"}, format: {textColor: "#dc2626"}}});
    await list(s, [range(0, 3)], ["Keep"]); s.goTo("D1"); const before = s.snapshot();
    const publications: unknown[] = []; const unsubscribe = s.subscribe(snapshot => {if (snapshot.workbook !== before.workbook) publications.push(snapshot.workbook);});
    try {expect(await s.pasteClipboard()).toMatchObject({status: "rejected", code: "dataValidation"});} finally {unsubscribe();}
    expect(publications).toEqual([]); expect(s.snapshot().workbook).toBe(before.workbook);
    expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(s.snapshot().history).toEqual(before.history);
    expect(s.snapshot().clipboard).toBe(before.clipboard); expect(s.snapshot().selection).toEqual(before.selection);
  } finally {s.dispose();}
});
