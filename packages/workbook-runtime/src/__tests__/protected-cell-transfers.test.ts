import {formatCellDisplay} from "@msheet/formula/display-format";
import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults} from "@msheet/core/protection";
import type {CellCoord, CellFormat} from "@msheet/core/types";
import {createWorkbookRuntime, loadWorkbookRuntime, exportWorkbookRangeDocument, importWorkbookRangeDocument,
  type WorkbookDocument, type WorkbookRuntime, type SingleWorkbookCommand} from "../index";

const id = "sheet-1", sourceId = "sheet-2", m3 = {row: 2, col: 12}, b6 = {row: 5, col: 1};
const range = (at: CellCoord, end = at) => ({start: at, end});
const kinds = ["copy", "move", "fillCopy", "fillSeries", "autofillCopy", "autofillSeries", "formats", "capturedPaste", "clipboard"] as const;
type Kind = typeof kinds[number];
function cell(at: CellCoord, value: number, format?: CellFormat) {
  return {...at, data: {content: {kind: "literal" as const, input: String(value), value: {kind: "number" as const, value}}, ...(format ? {format} : {})}};
}
function load(document: WorkbookDocument, recompute = false) {
  const loaded = loadWorkbookRuntime(document, recompute ? {resultAgreement: "recompute"} : {}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  return loaded.runtime;
}
async function fixture(kind: Kind = "copy", target = m3, format: CellFormat | undefined = {bold: true, hiddenFormula: true},
  protection = true, formatCells = true, ownDestination = false) {
  const seed = createWorkbookRuntime({rows: 20, cols: 26}, () => {});
  expect((await seed.execute({kind: "sheet.create", name: "Source"})).status).toBe("committed");
  const document: WorkbookDocument = JSON.parse(JSON.stringify(seed.snapshot().document())); seed.dispose();
  const sheet = document.sheets[id];
  sheet.columnFormats = [{start: 12, end: 12, format: {locked: false}}];
  if (protection) sheet.protection = {permissions: {...defaults, formatCells}};
  const fill = kind.startsWith("fill") || kind.startsWith("autofill");
  sheet.cells = kind === "move" ? [] : fill
    ? [cell({row: target.row - 1, col: target.col}, 7, format)] : [cell({row: 0, col: 0}, 7, format)];
  if (kind === "autofillSeries") sheet.cells = [cell({row: target.row - 2, col: target.col}, 5, format), ...sheet.cells];
  if (ownDestination) sheet.cells = [...sheet.cells, cell(target, 11, {locked: false, hiddenFormula: false, italic: true})];
  if (kind === "move") document.sheets[sourceId].cells = [cell({row: 0, col: 0}, 7, format)];
  return load(document, true);
}
function transfer(runtime: WorkbookRuntime, kind: Kind, target = m3): SingleWorkbookCommand {
  const seed = {row: target.row - 1, col: target.col};
  if (kind === "fillCopy" || kind === "fillSeries") return {kind: "range.fill", sheetId: id, range: range(seed, target),
    options: kind === "fillCopy" ? {kind: "copy", direction: "down"} : {kind: "series", direction: "down", seriesType: "number", step: 1}};
  if (kind === "autofillCopy" || kind === "autofillSeries") return {kind: "range.autofill", sheetId: id,
    source: range(kind === "autofillSeries" ? {row: target.row - 2, col: target.col} : seed, seed), target};
  if (kind === "copy" || kind === "move") return {kind: kind === "copy" ? "range.copy" : "range.move",
    sourceSheetId: kind === "move" ? sourceId : id, targetSheetId: id, sourceRange: range({row: 0, col: 0}), targetStart: target};
  const source = runtime.snapshot().captureRange(id, range({row: 0, col: 0}));
  if (kind === "formats") return {kind: "range.pasteSpecial", sources: [source], targetSheetId: id, targetRange: range(target),
    options: {mode: "formats", operation: "none", transpose: false, skipBlanks: false}};
  return {kind: "range.paste", source: kind === "clipboard" ? importWorkbookRangeDocument(JSON.parse(JSON.stringify(exportWorkbookRangeDocument(source)))) : source,
    targetSheetId: id, targetStart: target};
}

it.each(kinds)("protected %s preserves inherited M3 protection, exact history and strict reload", async kind => {
  const runtime = await fixture(kind);
  try {
    const before = runtime.snapshot().document();
    const result = await runtime.execute(transfer(runtime, kind));
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw Error(result.status);
    const snapshot = runtime.snapshot(), saved = snapshot.document();
    expect(snapshot.cell(id, m3)?.value).toEqual(kind === "formats" ? null : {kind: "number", value: kind === "fillSeries" ? 8 : kind === "autofillSeries" ? 9 : 7});
    expect(snapshot.authoredFormat(id, m3)).toEqual({bold: true, locked: false});
    expect(saved.sheets[id].cells).toHaveLength(kind === "move" ? 1 : kind === "autofillSeries" ? 3 : 2);
    expect(saved.sheets[sourceId].cells).toEqual([]);
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(saved);
    const reloaded = load(JSON.parse(JSON.stringify(saved)));
    try {expect(reloaded.snapshot().document()).toEqual(saved);} finally {reloaded.dispose();}
    expect((await runtime.execute({kind: "cells.write", sheetId: id, writes: [{...m3, input: "42"}]})).status).toBe("committed");
    expect(runtime.snapshot().cell(id, m3)?.value).toEqual({kind: "number", value: 42});
  } finally {runtime.dispose();}
});

it.each(kinds.filter(kind => kind !== "formats"))("protected %s preserves destination-owned hiddenFormula and rejects locked B6", async kind => {
  const runtime = await fixture(kind, m3, {bold: true, hiddenFormula: true}, true, true, true);
  const locked = await fixture(kind, b6);
  try {
    expect((await runtime.execute(transfer(runtime, kind))).status).toBe("committed");
    expect(runtime.snapshot().authoredFormat(id, m3)).toEqual({bold: true, locked: false, hiddenFormula: false});
    expect(runtime.snapshot().cell(id, m3)?.value).toEqual({kind: "number", value: kind === "fillSeries" ? 8 : kind === "autofillSeries" ? 9 : 7});
    expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(kind === "move" ? 1 : kind === "autofillSeries" ? 3 : 2);
    const before = locked.snapshot();
    expect(await locked.execute(transfer(locked, kind, b6))).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(locked.snapshot()).toBe(before);
  } finally {runtime.dispose(); locked.dispose();}
});

it("unprotected copy carries source protection and keeps default locking unchanged", async () => {
  const runtime = await fixture("copy", m3, {bold: true, hiddenFormula: true}, false);
  try {
    expect((await runtime.execute(transfer(runtime, "copy"))).status).toBe("committed");
    expect(runtime.snapshot().cell(id, m3)?.value).toEqual({kind: "number", value: 7});
    expect(runtime.snapshot().authoredFormat(id, m3)).toEqual({bold: true, hiddenFormula: true});
    expect(runtime.snapshot().authoredFormat(id, m3)?.locked).toBeUndefined(); // omitted means default locked
    expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(2);
    expect((await runtime.execute({kind: "sheet.protect", sheetId: id, definition: {permissions: {...defaults}}})).status).toBe("committed");
    const before = runtime.snapshot();
    expect(await runtime.execute({kind: "cells.write", sheetId: id, writes: [{...m3, input: "42"}]})).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});

it.each(kinds.filter(kind => kind !== "formats"))("without formatCells, %s carries content and keeps the entire destination format", async kind => {
  const runtime = await fixture(kind, m3, {bold: true, displayFormat: "0%"}, true, false, true);
  try {
    const before = runtime.snapshot().document();
    const result = await runtime.execute(transfer(runtime, kind));
    expect(result.status).toBe("committed");
    expect(runtime.snapshot().cell(id, m3)?.value).toEqual({kind: "number", value: kind === "fillSeries" ? 8 : kind === "autofillSeries" ? 9 : 7});
    expect(runtime.snapshot().authoredFormat(id, m3)).toEqual({locked: false, hiddenFormula: false, italic: true});
    expect(runtime.snapshot().cell(id, m3)?.format).toEqual({locked: false, hiddenFormula: false, italic: true});
    expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(kind === "move" ? 1 : kind === "autofillSeries" ? 3 : 2);
    if (result.status !== "committed") throw Error(result.status);
    const saved = runtime.snapshot().document();
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(saved);
    const reloaded = load(JSON.parse(JSON.stringify(saved)));
    try {expect(reloaded.snapshot().document()).toEqual(saved);} finally {reloaded.dispose();}
    const locked = await fixture(kind, b6, {bold: true, displayFormat: "0%"}, true, false);
    try {
      const lockedBefore = locked.snapshot();
      expect(await locked.execute(transfer(locked, kind, b6))).toMatchObject({status: "rejected", code: "worksheetProtected"});
      expect(locked.snapshot()).toBe(lockedBefore);
      expect(locked.snapshot().document().sheets[id].cells).toHaveLength(kind === "move" ? 0 : kind === "autofillSeries" ? 2 : 1);
    } finally {locked.dispose();}

  } finally {runtime.dispose();}
});

it("without formatCells, 0.5 keeps General italic and an absent destination stays sparse", async () => {
  const runtime = await fixture("copy", m3, {bold: true, displayFormat: "0%"}, true, false, true);
  const document: WorkbookDocument = JSON.parse(JSON.stringify(runtime.snapshot().document())); runtime.dispose();
  document.sheets[id].cells = [cell({row: 0, col: 0}, 0.5, {bold: true, displayFormat: "0%"}), cell(m3, 11, {italic: true, locked: false})];
  const loaded = load(document, true);
  try {
    expect((await loaded.execute(transfer(loaded, "copy"))).status).toBe("committed");
    expect(loaded.snapshot().cell(id, m3)?.value).toEqual({kind: "number", value: 0.5});
    expect(loaded.snapshot().authoredFormat(id, m3)).toEqual({italic: true, locked: false});
    expect(formatCellDisplay({input: loaded.snapshot().cell(id, m3)!.input, value: loaded.snapshot().cell(id, m3)!.value, format: loaded.snapshot().authoredFormat(id, m3)}, "en-US").text).toBe("0.5");
    const next = {row: 3, col: 12};
    expect((await loaded.execute(transfer(loaded, "copy", next))).status).toBe("committed");
    expect(loaded.snapshot().cell(id, next)?.format).toBeUndefined();
    expect(loaded.snapshot().authoredFormat(id, next)).toEqual({locked: false});
    expect(loaded.snapshot().document().sheets[id].cells).toHaveLength(3);
  } finally {loaded.dispose();}
});

it.each(["copy", "move", "fillCopy", "fillSeries", "autofillCopy", "formats", "capturedPaste", "clipboard"] as const)(
  "blank %s preserves stored destination protection across equal axis bands", async kind => {
    const runtime = await fixture(kind, m3, {}, false);
    const document: WorkbookDocument = JSON.parse(JSON.stringify(runtime.snapshot().document())); runtime.dispose();
    document.sheets[id].columnFormats = [{start: 0, end: 0, format: {bold: true}}, {start: 12, end: 12, format: {bold: true}}];
    document.sheets[id].protection = {permissions: {...defaults, formatCells: true}};
    document.sheets[id].cells = [cell(m3, 11, {locked: false, hiddenFormula: true})];
    document.sheets[sourceId].cells = [];
    document.sheets[sourceId].columnFormats = [{start: 0, end: 0, format: {bold: true}}];
    const loaded = load(document, true);
    try {
      expect((await loaded.execute(transfer(loaded, kind))).status).toBe("committed");
      expect(loaded.snapshot().authoredFormat(id, m3)).toEqual({bold: true, locked: false, hiddenFormula: true});
      expect(loaded.snapshot().cell(id, m3)?.value).toEqual(kind === "formats" || kind === "fillSeries" ? {kind: "number", value: 11} : null);
      expect(loaded.snapshot().document().sheets[id].cells).toHaveLength(1);
    } finally {loaded.dispose();}
  });

it("blank fill series removes redundant destination formatting and falls through the unlocked axis", async () => {
  const runtime = await fixture("fillSeries");
  const document: WorkbookDocument = JSON.parse(JSON.stringify(runtime.snapshot().document())); runtime.dispose();
  document.sheets[id].cells = [cell(m3, 11, {bold: true, locked: false})];
  const loaded = load(document, true);
  try {
    expect((await loaded.execute(transfer(loaded, "fillSeries"))).status).toBe("committed");
    expect(loaded.snapshot().cell(id, m3)?.value).toEqual({kind: "number", value: 11});
    expect(loaded.snapshot().cell(id, m3)?.format).toBeUndefined();
    expect(loaded.snapshot().authoredFormat(id, m3)).toEqual({locked: false});
    expect(loaded.snapshot().document().sheets[id].cells).toHaveLength(1);
  } finally {loaded.dispose();}
});

it.each(["unlocked", "locked"] as const)("border-only format paste checks %s blank target coverage and respects skipBlanks", async policy => {
  const runtime = await fixture();
  const document: WorkbookDocument = JSON.parse(JSON.stringify(runtime.snapshot().document())); runtime.dispose();
  document.sheets[id].cells = [];
  document.sheets[id].columnFormats = [{start: 0, end: 0, format: {locked: false}}, {start: 12, end: 12, format: {locked: false}}];
  const loaded = load(document, true), target = policy === "unlocked" ? m3 : b6;
  try {
    expect((await loaded.execute({kind: "cells.borders", sheetId: id, writes: [{row: 0, col: 0, side: "right", style: {color: "#ff0000"}}]})).status).toBe("committed");
    const command = transfer(loaded, "formats", target);
    if (command.kind !== "range.pasteSpecial") throw Error("Expected format paste");
    const before = loaded.snapshot();
    expect((await loaded.execute({...command, options: {...command.options, skipBlanks: true}})).status).toBe("unchanged");
    expect(loaded.snapshot()).toBe(before);
    const result = await loaded.execute(command);
    expect(result.status).toBe("committed");
    const edges = loaded.snapshot().document().sheets[id].borderEdges;
    expect(Object.keys(edges)).toEqual(policy === "locked" ? ["v:1:0", "v:2:5"] : ["v:1:0", "v:13:2"]);
    expect(edges[policy === "locked" ? "v:2:5" : "v:13:2"].start?.style.color).toBe("#ff0000");
    expect(loaded.snapshot().authoredFormat(id, target)).toEqual(policy === "locked" ? undefined : {locked: false});
    if (policy === "locked") {
      const beforeWrite = loaded.snapshot();
      expect(await loaded.execute({kind: "cells.write", sheetId: id, writes: [{...target, input: "42"}]})).toMatchObject({status: "rejected", code: "worksheetProtected"});
      expect(loaded.snapshot()).toBe(beforeWrite);
    }
    expect(loaded.snapshot().document().sheets[id].cells).toEqual([]);
  } finally {loaded.dispose();}
});

it.each([false, true])("same-sheet protected cut keeps individually unlocked cells, formatCells=%s", async formatCells => {
  const seed = await fixture();
  const document: WorkbookDocument = JSON.parse(JSON.stringify(seed.snapshot().document())); seed.dispose();
  delete document.sheets[id].columnFormats;
  document.sheets[id].protection = {permissions: {...defaults, formatCells}};
  document.sheets[id].cells = [cell({row: 1, col: 3}, 7, {locked: false}), cell({row: 1, col: 4}, 11, {locked: false})];
  const runtime = load(document, true);
  try {
    const before = runtime.snapshot().document();
    const result = await runtime.execute({kind: "range.move", sourceSheetId: id, targetSheetId: id,
      sourceRange: range({row: 1, col: 3}), targetStart: {row: 1, col: 4}});
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw Error(result.status);
    expect(runtime.snapshot().cell(id, {row: 1, col: 3})?.value).toBeNull();
    expect(runtime.snapshot().cell(id, {row: 1, col: 4})?.value).toEqual({kind: "number", value: 7});
    expect(runtime.snapshot().authoredFormat(id, {row: 1, col: 3})).toEqual({locked: false});
    expect(runtime.snapshot().authoredFormat(id, {row: 1, col: 4})).toEqual({locked: false});
    const saved = runtime.snapshot().document();
    expect(saved.sheets[id].cells).toHaveLength(2);
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(saved);
    const reloaded = load(JSON.parse(JSON.stringify(saved)));
    try {expect(reloaded.snapshot().document()).toEqual(saved);} finally {reloaded.dispose();}
  } finally {runtime.dispose();}
});

it.each(["copy", "move", "formats", "capturedPaste", "clipboard"] as const)("blank %s into absent M3 preserves protection across differing axes with exact history/reload", async kind => {
  const seed = await fixture(kind);
  const document: WorkbookDocument = JSON.parse(JSON.stringify(seed.snapshot().document())); seed.dispose();
  document.sheets[id].cells = [];
  document.sheets[id].columnFormats = [{start: 0, end: 0, format: {bold: true}}, {start: 12, end: 12, format: {locked: false}}];
  document.sheets[sourceId].cells = [];
  document.sheets[sourceId].columnFormats = [{start: 0, end: 0, format: {bold: true}}];
  const runtime = load(document, true);
  try {
    const before = runtime.snapshot().document();
    const result = await runtime.execute(transfer(runtime, kind));
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw Error(result.status);
    expect(runtime.snapshot().cell(id, m3)?.value).toBeNull();
    expect(runtime.snapshot().authoredFormat(id, m3)).toEqual({bold: true, locked: false});
    const saved = runtime.snapshot().document();
    expect(saved.sheets[id].cells).toHaveLength(1);
    expect(saved.sheets[sourceId].cells).toHaveLength(0);
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(saved);
    const reloaded = load(JSON.parse(JSON.stringify(saved)));
    try {expect(reloaded.snapshot().document()).toEqual(saved);} finally {reloaded.dispose();}
    expect((await runtime.execute({kind: "cells.write", sheetId: id, writes: [{...m3, input: "42"}]})).status).toBe("committed");
    expect(runtime.snapshot().cell(id, m3)?.value).toEqual({kind: "number", value: 42});
  } finally {runtime.dispose();}
});

it.each([false, true])("protected 2,300-cell format paste commits identically with skipBlanks=%s, including transpose", async skipBlanks => {
  const seed = await fixture();
  const document: WorkbookDocument = JSON.parse(JSON.stringify(seed.snapshot().document())); seed.dispose();
  document.sheets[id].gridRows = 2400;
  document.sheets[id].gridCols = 2400;
  document.sheets[id].cells = Array.from({length: 2300}, (_, row) => cell({row, col: 0}, 7, {bold: true, locked: false}));
  document.sheets[id].columnFormats = [{start: 0, end: 2399, format: {locked: false}}];
  for (const transpose of [false, true]) {
    const runtime = load(document, true);
    try {
      const source = runtime.snapshot().captureRange(id, range({row: 0, col: 0}, {row: 2299, col: 0}));
      const target = transpose ? range(m3, {row: 2, col: 2311}) : range(m3, {row: 2301, col: 12});
      expect((await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: id, targetRange: target,
        options: {mode: "formats", operation: "none", transpose, skipBlanks}})).status).toBe("committed");
      const cells = runtime.snapshot().document().sheets[id].cells;
      expect(cells).toHaveLength(4600);
      const pasted = cells.filter(cell => transpose ? cell.row === 2 && cell.col >= 12 : cell.col === 12);
      expect(pasted).toHaveLength(2300);
      expect(pasted.map(cell => cell.data.format)).toEqual(Array.from({length: 2300}, () => ({bold: true, locked: false})));
      expect(pasted.map(cell => cell.data.content)).toEqual(Array.from({length: 2300}, () => ({kind: "literal", input: "", value: null})));
    } finally {runtime.dispose();}
  }
});

it.each(["copy", "capturedPaste", "clipboard"] as const)("protected %s refuses a locked destination even when nothing changes", async kind => {
  const runtime = await fixture(kind, b6, undefined);
  try {
    const source = runtime.snapshot().captureRange(id, range(b6));
    const command: SingleWorkbookCommand = kind === "copy" ? {kind: "range.copy", sourceSheetId: id, targetSheetId: id,
      sourceRange: range(b6), targetStart: b6} : {kind: "range.paste", source: kind === "clipboard" ? importWorkbookRangeDocument(JSON.parse(JSON.stringify(exportWorkbookRangeDocument(source)))) : source,
      targetSheetId: id, targetStart: b6};
    const before = runtime.snapshot();
    expect(await runtime.execute(command)).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(1);
  } finally {runtime.dispose();}
});

it("Paste Formats without formatCells rejects an unchanged locked target", async () => {
  const runtime = await fixture("formats", b6, {}, true, false);
  try {
    const before = runtime.snapshot();
    expect(await runtime.execute(transfer(runtime, "formats", b6))).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(1);
  } finally {runtime.dispose();}
});

it("Paste Formats preserves destination-owned hiddenFormula and rejects editable targets without permission", async () => {
  const allowed = await fixture("formats", m3, {bold: true, hiddenFormula: true}, true, true, true);
  const denied = await fixture("formats", m3, {bold: true}, true, false, true);
  try {
    expect((await allowed.execute(transfer(allowed, "formats"))).status).toBe("committed");
    expect(allowed.snapshot().authoredFormat(id, m3)).toEqual({bold: true, locked: false, hiddenFormula: false});
    expect(allowed.snapshot().cell(id, m3)?.value).toEqual({kind: "number", value: 11});
    expect(allowed.snapshot().document().sheets[id].cells).toHaveLength(2);
    const before = denied.snapshot();
    expect(await denied.execute(transfer(denied, "formats"))).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(denied.snapshot()).toBe(before);
    expect(denied.snapshot().document().sheets[id].cells).toHaveLength(2);
  } finally {allowed.dispose(); denied.dispose();}
});
