import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {expect, it, vi} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {openPersistedWorkbookSession} from "../workbook-session-persistence";

it("captures host formula definitions before storage load and retains them across replacement and New", async () => {
  const definition = {id: "custom", canonicalName: "CUSTOM", category: "test", impl: () => ({kind: "number" as const, value: 7})};
  const runtime = {formulaFunctionPacks: [{functions: [definition]}], rows: 12, cols: 8};
  let release!: (value: null) => void;
  const saved: string[] = [], onError = vi.fn();
  const opening = openPersistedWorkbookSession({runtime,
    backend: {load: () => new Promise<null>(resolve => {release = resolve;}), save: async raw => {saved.push(raw);}},
    onError, onState: () => {}});
  definition.impl = () => ({kind: "number", value: 99});
  release(null);
  const owner = await opening;
  const write = async () => {
    expect(await owner.session.pasteText("=CUSTOM()")).toMatchObject({status: "committed"});
    expect(owner.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 7});
    await owner.flush();
    expect(onError).not.toHaveBeenCalled();
    const adapter = new RuntimeMsheetFormatAdapter({formulaFunctionPacks: [{functions: [
      {...definition, impl: () => ({kind: "number", value: 7})},
    ]}]});
    const imported = await adapter.import(new TextEncoder().encode(saved.at(-1)!));
    expect(imported.document.results.cells["sheet-1"]).toEqual([{row: 0, col: 0, data: {value: {kind: "number", value: 7}}}]);
  };
  try {
    await write();
    const document = owner.session.snapshot().workbook.document();
    definition.impl = () => ({kind: "number", value: 123});
    owner.replaceDocument(document); await owner.flush();
    expect(owner.session.snapshot().workbook.document()).toEqual(document);
    owner.createNewWorkbook(); await write();
  } finally {owner.dispose(); await owner.flush();}
});

it("owns arithmetic, dimensions and limits before asynchronous startup and later replacements", async () => {
  const numericBackend = {...numberBackend, add: (a: Parameters<typeof numberBackend.add>[0], b: Parameters<typeof numberBackend.add>[1]) => numberBackend.fromNumber(a.value + b.value + 10)};
  const runtime = {numericBackend, rows: 12, cols: 8, calculationLimits: {maxMaterializedCells: 1_000_000}};
  let release!: (value: null) => void;
  const onError = vi.fn();
  const opening = openPersistedWorkbookSession({runtime,
    backend: {load: () => new Promise<null>(resolve => {release = resolve;}), save: async () => {}}, onError, onState: () => {}});
  runtime.rows = 1; runtime.cols = 1; runtime.calculationLimits.maxMaterializedCells = 0;
  numericBackend.add = numberBackend.add;
  release(null);
  const owner = await opening;
  try {
    for (const fresh of [false, true]) {
      if (fresh) owner.createNewWorkbook();
      expect(owner.session.snapshot().workbook.sheet("sheet-1")).toMatchObject({rows: 12, columns: 8});
      expect(await owner.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 11, col: 7, input: "=1+2"}]})).toMatchObject({status: "committed"});
      expect(owner.session.snapshot().workbook.cell("sheet-1", {row: 11, col: 7})?.value).toEqual({kind: "number", value: 13});
      await owner.flush(); expect(onError).not.toHaveBeenCalled();
    }
  } finally {owner.dispose(); await owner.flush();}
});
