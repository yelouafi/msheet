import {expect, it} from "vitest";
import {createWorkbookRuntime, type WorkbookCommand} from "../index";

it("stores selected Text fields exactly while Automatic still produces typed numeric data", async () => {
  const runtime = createWorkbookRuntime({settings: {locale: "en-US"}}, () => {});
  try {
    const text = ["00123", "+441234567890", "12345678901234567", "=1+1", "TRUE", "2026-10-19",
      "'literal", "  padded  ", "one\r\ntwo\rthree\nfour", "München, 東京"];
    expect(await runtime.execute({kind: "sheet.createFromRows", name: "Imported", rows: [[...text, "12.5", ""]],
      options: {columnTypes: [...text.map(() => "text" as const), "automatic", "text"]}})).toMatchObject({status: "committed"});
    const snapshot = runtime.snapshot(), cells = snapshot.document().sheets["sheet-2"].cells;
    expect(cells).toHaveLength(11);
    for (const [col, value] of text.entries()) {
      expect(snapshot.cell("sheet-2", {row: 0, col})).toMatchObject({value, source: {kind: "text"}});
      expect(cells.find(cell => cell.col === col)?.data.content).toMatchObject({kind: "literal", value, source: {kind: "text"}});
      expect(snapshot.cell("sheet-2", {row: 0, col})?.format).toBeUndefined();
    }
    expect(snapshot.cell("sheet-2", {row: 0, col: 10})).toMatchObject({value: {kind: "number", value: 12.5}, source: {kind: "number"}});
    expect(snapshot.cell("sheet-2", {row: 0, col: 11})).toBeUndefined();
  } finally {runtime.dispose();}
});

it("defaults to literal formulas separately from Automatic scalar conversion", async () => {
  const runtime = createWorkbookRuntime({settings: {locale: "en-US"}}, () => {});
  try {
    const literals = ["=1+1", "  =1+1", "+441234567890", "\t+1+1", "'00123"];
    expect(await runtime.execute({kind: "sheet.createFromRows", name: "Safe", rows: [[...literals, "12.5", "TRUE", "2026-10-19"]]}))
      .toMatchObject({status: "committed"});
    const snapshot = runtime.snapshot();
    for (const [col, value] of literals.entries()) expect(snapshot.cell("sheet-2", {row: 0, col})).toMatchObject({value, source: {kind: "text"}});
    expect(snapshot.cell("sheet-2", {row: 0, col: 5})?.value).toEqual({kind: "number", value: 12.5});
    expect(snapshot.cell("sheet-2", {row: 0, col: 6})).toMatchObject({value: true, source: {kind: "boolean"}});
    expect(snapshot.cell("sheet-2", {row: 0, col: 7})).toMatchObject({value: {kind: "number", value: 46314}, source: {kind: "temporal"}});
  } finally {runtime.dispose();}
});

it("executes explicitly imported formulas only in Automatic columns", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    expect(await runtime.execute({kind: "sheet.createFromRows", name: "Opt in", rows: [["=1+1", "=1+1", "+2+3"]],
      options: {importFormulas: true, columnTypes: ["automatic", "text", "automatic"]}})).toMatchObject({status: "committed"});
    expect(runtime.snapshot().cell("sheet-2", {row: 0, col: 0})).toMatchObject({value: {kind: "number", value: 2}, source: {kind: "formula"}});
    expect(runtime.snapshot().cell("sheet-2", {row: 0, col: 1})).toMatchObject({value: "=1+1", source: {kind: "text"}});
    expect(runtime.snapshot().cell("sheet-2", {row: 0, col: 2})).toMatchObject({value: {kind: "number", value: 5}, source: {kind: "formula"}});
  } finally {runtime.dispose();}
});

it("rejects malformed interpretation options atomically without consuming a sheet identity", async () => {
  const runtime = createWorkbookRuntime({rows: 1, cols: 1}, () => {});
  try {
    const before = runtime.snapshot();
    for (const options of [null, [], {importFormulas: "yes"}, {unknown: true}, {columnTypes: "text"},
      {columnTypes: ["text"]}, {columnTypes: ["text", "invalid"]}, {columnTypes: Array(2)}, {columnTypes: ["text", "text", "text"]}]) {
      expect(await runtime.execute({kind: "sheet.createFromRows", name: "Invalid", rows: [["00123", "=1+1"]], options} as WorkbookCommand))
        .toMatchObject({status: "rejected", code: "invalidSheetRows"});
      expect(runtime.snapshot()).toBe(before);
    }
    expect(await runtime.execute({kind: "sheet.createFromRows", name: "Valid", rows: [["ok"]]})).toMatchObject({status: "committed"});
    expect(runtime.snapshot().sheets[1].id).toBe("sheet-2");
  } finally {runtime.dispose();}
});

it("owns column choices and raw strings at submission", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    const rows = [["00123", "=1+1"]], columnTypes: ("automatic" | "text")[] = ["text", "automatic"];
    const options: {columnTypes: typeof columnTypes; importFormulas: boolean} = {columnTypes, importFormulas: false};
    const pending = runtime.execute({kind: "sheet.createFromRows", name: "Captured", rows, options});
    columnTypes[0] = "automatic"; options.importFormulas = true; rows[0][0] = "changed";
    expect(await pending).toMatchObject({status: "committed"});
    expect(runtime.snapshot().cell("sheet-2", {row: 0, col: 0})?.value).toBe("00123");
    expect(runtime.snapshot().cell("sheet-2", {row: 0, col: 1})?.value).toBe("=1+1");
  } finally {runtime.dispose();}
});
