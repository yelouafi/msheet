import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../runtime";

it.each(["Choices", "VRAI"])("preserves moved list scope for %s through XLSX and later source changes", async name => {
  const runtime = createWorkbookRuntime({rows: 12, cols: 8}, () => {});
  const source = "sheet-1", target = "sheet-2", destination = {row: 5, col: 2};
  async function commit(command: WorkbookCommand) {expect(await runtime.execute(command)).toMatchObject({status: "committed"});}
  try {
    await commit({kind: "sheet.rename", sheetId: source, name: "Source"});
    await commit({kind: "sheet.create", name: "Target"});
    for (const [sheetId, input] of [[source, "Original"], [target, "Wrong"]]) {
      await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input}]});
      await commit({kind: "name.setRange", sheetId, name, scope: {kind: "worksheet", sheetId}, start: {row: 0, col: 1}});
    }
    await commit({kind: "cells.write", sheetId: target, writes: [{row: 0, col: 4, input: "=_msheet_list_1"}]});
    await commit({kind: "cells.write", sheetId: source, writes: [{row: 0, col: 0, input: "Original"}]});
    await commit({kind: "dataValidation.create", sheetId: source, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}],
      condition: {kind: "list", source: {kind: "namedRange", name}}, allowBlank: false, invalidBehavior: "reject",
    }});
    await commit({kind: "range.move", sourceSheetId: source, targetSheetId: target,
      sourceRange: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, targetStart: destination});
    await commit({kind: "sheet.rename", sheetId: source, name: "Input Data"});
    const before = runtime.snapshot(), document = before.document();
    const unresolved = before.cell(target, {row: 0, col: 4})?.value;
    expect(unresolved).toMatchObject({kind: "error", type: "#NAME?"});
    expect(before.dataValidation(target, destination)?.list).toEqual({values: ["Original"]});
    expect(before.dataValidation(source, {row: 1, col: 0})?.list).toEqual({values: ["Original"]});
    const exported = await serializeRuntimeXlsxWorkbook(document);
    const imported = await parseRuntimeXlsxWorkbook(exported.bytes, {}, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().document()).toEqual(document);
    const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const reopened = loaded.runtime;
      expect(reopened.snapshot().dataValidation(target, destination)?.list).toEqual({values: ["Original"]});
      expect(reopened.snapshot().dataValidation(source, {row: 1, col: 0})?.list).toEqual({values: ["Original"]});
      expect(reopened.snapshot().cell(target, {row: 0, col: 4})?.value).toEqual(unresolved);
      const unchanged = reopened.snapshot();
      expect(await reopened.execute({kind: "cells.write", sheetId: target, writes: [{...destination, input: "Wrong"}]}))
        .toMatchObject({status: "rejected", code: "dataValidation"});
      expect(reopened.snapshot()).toBe(unchanged);
      expect(await reopened.execute({kind: "cells.write", sheetId: source, writes: [{row: 0, col: 1, input: "Updated"}]})).toMatchObject({status: "committed"});
      expect(reopened.snapshot().dataValidation(target, destination)?.list).toEqual({values: ["Updated"]});
      expect(await reopened.execute({kind: "cells.write", sheetId: target, writes: [{...destination, input: "Updated"}]})).toMatchObject({status: "committed"});
      expect(await reopened.execute({kind: "cells.write", sheetId: source, writes: [{row: 1, col: 1, input: "Retargeted"}]})).toMatchObject({status: "committed"});
      expect(await reopened.execute({kind: "name.setRange", sheetId: source, name, scope: {kind: "worksheet", sheetId: source}, start: {row: 1, col: 1}})).toMatchObject({status: "committed"});
      expect(reopened.snapshot().dataValidation(target, destination)?.list).toEqual({values: ["Retargeted"]});
      expect(await reopened.execute({kind: "cells.write", sheetId: target, writes: [{...destination, input: "Retargeted"}]})).toMatchObject({status: "committed"});
      const copied = {row: 4, col: 3};
      expect(await reopened.execute({kind: "range.copy", sourceSheetId: target, targetSheetId: source,
        sourceRange: {start: destination, end: destination}, targetStart: copied})).toMatchObject({status: "committed"});
      expect(reopened.snapshot().dataValidation(source, copied)?.list).toEqual({values: ["Retargeted"]});
      expect(exported.warnings).toEqual([]);
      expect(imported.warnings).toEqual([]);
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it.each(["unresolved", "deleted"] as const)("does not capture a destination name for a moved %s list", async kind => {
  const runtime = createWorkbookRuntime({rows: 12, cols: 8}, () => {});
  const source = "sheet-1", target = "sheet-2", destination = {row: 5, col: 2};
  async function commit(command: WorkbookCommand) {expect(await runtime.execute(command)).toMatchObject({status: "committed"});}
  try {
    await commit({kind: "sheet.rename", sheetId: source, name: "Source"});
    await commit({kind: "sheet.create", name: "Target"});
    await commit({kind: "cells.write", sheetId: target, writes: [{row: 0, col: 1, input: "Wrong"}]});
    await commit({kind: "name.setRange", sheetId: target, name: "Choices", scope: {kind: "worksheet", sheetId: target}, start: {row: 0, col: 1}});
    if (kind === "deleted") await commit({kind: "name.setRange", sheetId: source, name: "Choices", scope: {kind: "worksheet", sheetId: source}, start: {row: 0, col: 1}});
    await commit({kind: "dataValidation.create", sheetId: source, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
      condition: {kind: "list", source: {kind: "namedRange", name: "Choices"}}, allowBlank: true, invalidBehavior: "reject",
    }});
    await commit({kind: "range.move", sourceSheetId: source, targetSheetId: target,
      sourceRange: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, targetStart: destination});
    if (kind === "deleted") {
      await commit({kind: "sheet.delete", sheetId: source});
      await commit({kind: "sheet.create", name: "Source"});
      await commit({kind: "cells.write", sheetId: "sheet-3", writes: [{row: 0, col: 1, input: "Replacement"}]});
      await commit({kind: "name.setRange", sheetId: "sheet-3", name: "Choices", scope: {kind: "worksheet", sheetId: "sheet-3"}, start: {row: 0, col: 1}});
    }
    expect(runtime.snapshot().dataValidation(target, destination)?.list?.values).toEqual([]);
    const exported = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const imported = await parseRuntimeXlsxWorkbook(exported.bytes, {}, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
    const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const reopened = loaded.runtime;
      const targetId = reopened.snapshot().sheets.find(sheet => sheet.name === "Target")!.id;
      const sourceId = reopened.snapshot().sheets.find(sheet => sheet.name === "Source")!.id;
      expect(reopened.snapshot().dataValidation(targetId, destination)?.list?.values).toEqual([]);
      for (const input of ["Wrong", "Replacement"]) {
        const before = reopened.snapshot();
        expect(await reopened.execute({kind: "cells.write", sheetId: targetId, writes: [{...destination, input}]})).toMatchObject({status: "rejected", code: "dataValidation"});
        expect(reopened.snapshot()).toBe(before);
      }
      if (kind === "unresolved") {
        expect(await reopened.execute({kind: "cells.write", sheetId: sourceId, writes: [{row: 0, col: 1, input: "Created later"}]})).toMatchObject({status: "committed"});
        expect(await reopened.execute({kind: "name.setRange", sheetId: sourceId, name: "Choices", scope: {kind: "worksheet", sheetId: sourceId}, start: {row: 0, col: 1}})).toMatchObject({status: "committed"});
        expect(reopened.snapshot().dataValidation(targetId, destination)?.list).toEqual({values: ["Created later"]});
      }
      expect(exported.warnings).toEqual([]);
      expect(imported.warnings).toEqual([]);
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
