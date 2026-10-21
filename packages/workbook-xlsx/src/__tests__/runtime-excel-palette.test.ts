import {expect, it} from "vitest";
import {loadWorkbookRuntime, type WorkbookSnapshot} from "@msheet/workbook-runtime";
import {readXlsx} from "@msheet/xlsx";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {RuntimeWorkbookXlsxAdapter} from "../runtime-workbook-xlsx-adapter";

const adapter = new RuntimeWorkbookXlsxAdapter({});
const half = 0.499984740745262; // Literal Excel 16.114 serialization, not rounded back to 0.5.
const palette = {colors: {
  lt1: "#ffffff", dk1: "#000000", lt2: "#e7e6e6", dk2: "#44546a",
  accent1: "#4472c4", accent2: "#ed7d31", accent3: "#a5a5a5", accent4: "#ffc000",
  accent5: "#5b9bd5", accent6: "#70ad47", hlink: "#0563c1", folHlink: "#954f72",
}};
const linkedEdges = [["h:6:5", "end"], ["h:7:5", "start"], ["v:5:6", "end"], ["v:6:6", "start"]] as const;
const rgbEdges = [["h:6:6", "end"], ["h:7:6", "start"], ["v:6:6", "end"], ["v:7:6", "start"]] as const;
function controls(snapshot: WorkbookSnapshot, plain: string, tinted: string, continuedValue: 33 | 37) {
  expect(snapshot.sheets).toHaveLength(2);
  expect(snapshot.defaultTextColor).toEqual({kind: "theme", slot: "dk1"});
  for (const {id} of snapshot.sheets) {
    for (const [row, field] of [[2, "textColor"], [4, "bgColor"]] as const) {
      expect([0, 1, 2, 3].map(col => snapshot.cell(id, {row, col})?.format?.[field])).toEqual([
        {kind: "theme", slot: "dk1"}, "#404040", {kind: "theme", slot: "dk1", tint: half}, "#9f9f9f",
      ]);
      expect([0, 1, 2, 3].map(col => snapshot.format(id, {row, col}).format?.[field])).toEqual([
        {hex: plain}, {hex: "#404040"}, {hex: tinted}, {hex: "#9f9f9f"},
      ]);
    }
    const raw = snapshot.document().sheets[id].borderEdges;
    expect([0, 1, 2, 3].map(col => raw[`h:6:${col}`]?.end?.style.color)).toEqual([
      {kind: "theme", slot: "dk1"}, "#404040", {kind: "theme", slot: "dk1", tint: half}, "#9f9f9f",
    ]);
    expect([0, 1, 2, 3].map(col => snapshot.resolvedBorders(id)[`h:6:${col}`]?.end?.style.color)).toEqual([
      {hex: plain}, {hex: "#404040"}, {hex: tinted}, {hex: "#9f9f9f"},
    ]);
    expect(snapshot.cell(id, {row: 8, col: 0})?.format?.textColor).toBeUndefined();
    expect(snapshot.format(id, {row: 8, col: 0}).format?.textColor).toEqual({hex: plain});
    expect([5, 6, 7].map(col => snapshot.cell(id, {row: 8, col})?.value)).toEqual([
      {kind: "number", value: 10}, {kind: "number", value: 20}, {kind: "number", value: 30},
    ]);
    expect(snapshot.cell(id, {row: 8, col: 7})?.input).toBe("=F9+G9");
  }
  const id = snapshot.sheets[0].id;
  expect([5, 6].map(col => snapshot.cell(id, {row: 2, col})?.format?.textColor)).toEqual([{kind: "theme", slot: "dk1"}, "#205080"]);
  expect([5, 6].map(col => snapshot.format(id, {row: 2, col}).format?.textColor)).toEqual([{hex: plain}, {hex: "#205080"}]);
  expect([5, 6].map(col => snapshot.cell(id, {row: 4, col})?.format?.bgColor)).toEqual([{kind: "theme", slot: "dk1", tint: half}, "#72a7dc"]);
  expect([5, 6].map(col => snapshot.format(id, {row: 4, col}).format?.bgColor)).toEqual([{hex: tinted}, {hex: "#72a7dc"}]);
  expect(linkedEdges).toHaveLength(4); expect(rgbEdges).toHaveLength(4);
  const raw = snapshot.document().sheets[id].borderEdges, resolved = snapshot.resolvedBorders(id);
  for (const [key, owner] of linkedEdges) {
    expect(raw[key]?.[owner]?.style.color).toEqual({kind: "theme", slot: "dk1", tint: half});
    expect(resolved[key]?.[owner]?.style.color).toEqual({hex: tinted});
  }
  for (const [key, owner] of rgbEdges) {
    expect(raw[key]?.[owner]?.style.color).toBe("#72a7dc");
    expect(resolved[key]?.[owner]?.style.color).toEqual({hex: "#72a7dc"});
  }
  expect(snapshot.cell(id, {row: 9, col: 5})?.value).toEqual({kind: "number", value: continuedValue === 33 ? 13 : 17});
  expect(snapshot.cell(id, {row: 9, col: 7})?.input).toBe("=F10+G9");
  expect(snapshot.cell(id, {row: 9, col: 7})?.value).toEqual({kind: "number", value: continuedValue});
  expect(Object.values(snapshot.tables)).toHaveLength(1);
}

it("continues actual Excel palette/save output with raw links, RGB twins, exact history and native/XLSX reopening", async () => {
  const fsModule = "node:fs/promises", {readFile} = await import(fsModule);
  const bytes = new Uint8Array(await readFile(new URL("../../test-data/color-themes/excel-palette-resaved.xlsx", import.meta.url)));
  const {workbook} = await readXlsx(bytes);
  expect(workbook.colorTheme).toEqual(palette);
  expect(workbook.defaultFontColor).toEqual({kind: "theme", slot: "dk1"});
  expect(workbook.sheets).toHaveLength(2);
  const g7 = workbook.sheets[0].cells.find(cell => cell.row === 6 && cell.col === 6)!;
  expect(g7).toBeDefined();
  const border = workbook.styles[g7.styleIndex!].border;
  expect([border?.left?.color, border?.right?.color, border?.top?.color, border?.bottom?.color]).toEqual(["#72a7dc", "#72a7dc", "#72a7dc", "#72a7dc"]);
  const imported = await adapter.import(bytes), document = imported.document;
  expect(imported.diagnostics.filter(item => item.code === "unsupported-cell-style" || /table theme colors/.test(item.message))).toEqual([]);
  expect(document.sheetOrder).toHaveLength(2);
  expect(document.sheets[document.sheetOrder[0]].cells).toHaveLength(47);
  expect(document.sheets[document.sheetOrder[1]].cells).toHaveLength(21);
  const loaded = loadWorkbookRuntime(document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime;
  try {
    const before = runtime.snapshot();
    controls(before, "#000000", "#7f7f7f", 33);
    const result = await runtime.execute({kind: "workbook.setColorTheme", expectedColorTheme: before.colorTheme,
      colorTheme: {colors: {...before.colorTheme.colors, dk1: "#808080"}}});
    expect(result.status).toBe("committed"); if (result.status !== "committed") throw Error("Expected palette commit");
    const changed = runtime.snapshot();
    expect(changed.colorTheme.colors.dk1).toBe("#808080");
    expect(changed.document().sheets).toEqual(document.sheets);
    controls(changed, "#808080", "#bfbfbf", 33);
    controls(before, "#000000", "#7f7f7f", 33);
    await runtime.restore(result.commit.history, "undo");
    expect(runtime.snapshot().document()).toEqual(document);
    controls(runtime.snapshot(), "#000000", "#7f7f7f", 33);
    await runtime.restore(result.commit.history, "redo");
    expect(runtime.snapshot().document()).toEqual(changed.document());
    expect((await runtime.execute({kind: "cells.write", sheetId: document.sheetOrder[0], writes: [{row: 9, col: 5, input: "17"}]})).status).toBe("committed");
    controls(runtime.snapshot(), "#808080", "#bfbfbf", 37);
    const continued = runtime.snapshot().document(), native = new RuntimeMsheetFormatAdapter({});
    const nativeReopened = await native.import((await native.export(continued)).bytes);
    expect(nativeReopened.document).toEqual(continued);
    const xlsxReopened = await adapter.import((await adapter.export(continued)).bytes);
    for (const reopened of [nativeReopened, xlsxReopened]) {
      const next = loadWorkbookRuntime(reopened.document, {}, () => {});
      expect(next.status).toBe("loaded"); if (next.status !== "loaded") throw Error(next.message);
      try {
        expect(next.runtime.snapshot().colorTheme).toEqual({colors: {...palette.colors, dk1: "#808080"}});
        controls(next.runtime.snapshot(), "#808080", "#bfbfbf", 37);
      } finally { next.runtime.dispose(); }
    }
  } finally { runtime.dispose(); }
});
