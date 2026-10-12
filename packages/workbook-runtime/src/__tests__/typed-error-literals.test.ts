import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime} from "../index";

const sheetId = "sheet-1", origin = {row: 0, col: 0};
const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};

// Literal oracles from Excel 16.113.3, 2026-10-12.
it("typed NA drives ISNA, ISTEXT, ERROR.TYPE, IFERROR and SUM as an error", async () => {
  const runtime = createWorkbookRuntime(options, error => {throw error;});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{...origin, input: "#N/A"}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      '=ISNA(A1)', '=ISTEXT(A1)', '=ERROR.TYPE(A1)', '=IFERROR(A1,"x")', '=SUM(A1)',
    ].map((input, row) => ({row, col: 1, input}))})).status).toBe("committed");
    const snapshot = runtime.snapshot();
    expect(snapshot.document().sheets[sheetId].cells).toHaveLength(6);
    expect(snapshot.document().results.cells[sheetId]).toHaveLength(6);
    expect(snapshot.cell(sheetId, origin)).toMatchObject({input: "#N/A", value: {kind: "error", type: "#N/A"}});
    expect(snapshot.cell(sheetId, origin)?.source).toBeUndefined();
    expect([0, 1, 2, 3, 4].map(row => snapshot.cell(sheetId, {row, col: 1})?.value)).toEqual([
      true, false, {kind: "number", value: 7}, "x", {kind: "error", type: "#N/A"},
    ]);
  } finally {runtime.dispose();}
});

it.each([
  ["#n/a", "#N/A", 7], ["#div/0!", "#DIV/0!", 2], ["#VALUE!", "#VALUE!", 3],
  ["#REF!", "#REF!", 4], ["#NAME?", "#NAME?", 5], ["#NUM!", "#NUM!", 6], ["#NULL!", "#NULL!", 1],
  ["#VaLuE!", "#VALUE!", 3], ["#DiV/0!", "#DIV/0!", 2],
])("publishes canonical %s with editor input and error classification", async (input, canonical, code) => {
  const runtime = createWorkbookRuntime(options, error => {throw error;});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {...origin, input}, {row: 0, col: 1, input: "=ISERROR(A1)"}, {row: 0, col: 2, input: "=ERROR.TYPE(A1)"},
    ]})).status).toBe("committed");
    const snapshot = runtime.snapshot();
    expect(snapshot.document().sheets[sheetId].cells).toHaveLength(3);
    expect(snapshot.cell(sheetId, origin)).toMatchObject({input: canonical, value: {kind: "error", type: canonical}});
    expect(snapshot.cell(sheetId, origin)?.source).toBeUndefined();
    expect(snapshot.cellEditorInput(sheetId, origin)).toBe(canonical);
    expect(snapshot.cell(sheetId, {row: 0, col: 1})?.value).toBe(true);
    expect(snapshot.cell(sheetId, {row: 0, col: 2})?.value).toEqual({kind: "number", value: code});
  } finally {runtime.dispose();}
});

it.each([
  [" #N/A", " #N/A", 5], ["#N/A ", "#N/A ", 5], ["'#N/A", "#N/A", 4], ["#N/Ax", "#N/Ax", 5],
  ["#SPILL!", "#SPILL!", 7], ["#CALC!", "#CALC!", 6], ["#CYCLE!", "#CYCLE!", 7],
  ["#FIELD!", "#FIELD!", 7],
  ["#GETTING_DATA", "#GETTING_DATA", 13], ["#VALEUR!", "#VALEUR!", 8],
])("keeps typed %s as text with its exact length", async (input, value, length) => {
  const runtime = createWorkbookRuntime(options, error => {throw error;});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {...origin, input}, {row: 0, col: 1, input: "=ISTEXT(A1)"}, {row: 0, col: 2, input: "=LEN(A1)"},
    ]})).status).toBe("committed");
    const snapshot = runtime.snapshot();
    expect(snapshot.document().sheets[sheetId].cells).toHaveLength(3);
    expect(snapshot.cell(sheetId, origin)).toMatchObject({input, value, source: {kind: "text"}});
    expect(snapshot.cell(sheetId, {row: 0, col: 1})?.value).toBe(true);
    expect(snapshot.cell(sheetId, {row: 0, col: 2})?.value).toEqual({kind: "number", value: length});
  } finally {runtime.dispose();}
});

it("find replacement guards Paste Values text that looks like an error", async () => {
  const runtime = createWorkbookRuntime(options, error => {throw error;});
  const target = {row: 1, col: 0};
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {...origin, input: '=\"#N/A\"'}, {row: 1, col: 1, input: "=ISTEXT(A2)"},
    ]})).status).toBe("committed");
    const source = runtime.snapshot().captureRange(sheetId, {start: origin, end: origin});
    expect((await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: sheetId,
      targetRange: {start: target, end: target}, options: {mode: "values", operation: "none", transpose: false, skipBlanks: false}})).status).toBe("committed");
    const before = runtime.snapshot();
    expect(before.document().sheets[sheetId].cells).toHaveLength(3);
    expect(before.cell(sheetId, target)).toMatchObject({input: "#N/A", value: "#N/A"});
    expect(before.cellEditorInput(sheetId, target)).toBe("'#N/A");
    const replacements = before.findReplacements({sheetId, range: {start: target, end: target}, query: "#N/A", replacement: "#n/a"});
    expect(replacements).toHaveLength(1);
    expect(replacements[0]).toMatchObject({input: "'#n/a", count: 1, match: {address: "A2", input: "#N/A"}});
    expect(runtime.snapshot()).toBe(before);
    const result = await runtime.execute({kind: "cells.write", sheetId,
      writes: replacements.map(({match, input}) => ({row: match.row, col: match.col, input}))});
    expect(result.status).toBe("committed");
    const after = runtime.snapshot();
    expect(after.document().sheets[sheetId].cells).toHaveLength(3);
    expect(after.cell(sheetId, target)).toMatchObject({input: "'#n/a", value: "#n/a", source: {kind: "text"}});
    expect(after.cell(sheetId, {row: 1, col: 1})?.value).toBe(true);
    expect(before.cell(sheetId, target)?.value).toBe("#N/A");
  } finally {runtime.dispose();}
});

it("find replacement reparses a real error literal as an error", async () => {
  const runtime = createWorkbookRuntime(options, error => {throw error;});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {...origin, input: "#N/A"}, {row: 0, col: 1, input: "=ISTEXT(A1)"}, {row: 0, col: 2, input: "=ERROR.TYPE(A1)"},
    ]})).status).toBe("committed");
    const before = runtime.snapshot();
    const caseOnly = before.findReplacements({sheetId, range: {start: origin, end: origin}, query: "#N/A", replacement: "#n/a"});
    expect(caseOnly).toHaveLength(1);
    expect(caseOnly[0]).toMatchObject({input: "#n/a", count: 1});
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{...origin, input: caseOnly[0].input}]})).status).toBe("unchanged");
    expect(runtime.snapshot()).toBe(before);
    const replacements = before.findReplacements({sheetId, range: {start: origin, end: origin}, query: "#N/A", replacement: "#value!"});
    expect(replacements).toHaveLength(1);
    expect(replacements[0]).toMatchObject({input: "#value!", count: 1});
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{...origin, input: replacements[0].input}]})).status).toBe("committed");
    const after = runtime.snapshot();
    expect(after.document().sheets[sheetId].cells).toHaveLength(3);
    expect(after.cell(sheetId, origin)).toMatchObject({input: "#VALUE!", value: {kind: "error", type: "#VALUE!"}});
    expect(after.cell(sheetId, origin)?.source).toBeUndefined();
    expect(after.cellEditorInput(sheetId, origin)).toBe("#VALUE!");
    expect(after.cell(sheetId, {row: 0, col: 1})?.value).toBe(false);
    expect(after.cell(sheetId, {row: 0, col: 2})?.value).toEqual({kind: "number", value: 3});
  } finally {runtime.dispose();}
});

it("Paste Values NA survives writing back the published editor input", async () => {
  const runtime = createWorkbookRuntime(options, error => {throw error;});
  const target = {row: 1, col: 0};
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{...origin, input: "=NA()"}]})).status).toBe("committed");
    const source = runtime.snapshot().captureRange(sheetId, {start: origin, end: origin});
    expect((await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: sheetId,
      targetRange: {start: target, end: target}, options: {mode: "values", operation: "none", transpose: false, skipBlanks: false}})).status).toBe("committed");
    const before = runtime.snapshot();
    expect(before.document().sheets[sheetId].cells).toHaveLength(2);
    expect(before.cell(sheetId, target)).toMatchObject({input: "#N/A", value: {kind: "error", type: "#N/A"}});
    expect(before.cell(sheetId, target)?.source).toBeUndefined();
    expect(before.cellEditorInput(sheetId, target)).toBe("#N/A");
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{...target, input: before.cellEditorInput(sheetId, target)}]})).status).toBe("unchanged");
    expect(runtime.snapshot().document()).toEqual(before.document());
    expect(runtime.snapshot().cell(sheetId, target)?.value).toEqual({kind: "error", type: "#N/A"});
  } finally {runtime.dispose();}
});
