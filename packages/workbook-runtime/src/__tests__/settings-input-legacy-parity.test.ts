import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";

const sheetId = "sheet-1", point = {row: 0, col: 0};
type Runtime = ReturnType<typeof createWorkbookRuntime>;
const write = (input: string, col = 0): WorkbookCommand => ({kind: "cells.write", sheetId, writes: [{row: 0, col, input}]});

it("preserves committed text when separator settings change", async () => {
  await withRuntime(async (runtime, commit) => {
    await commit(write("1.234,5"));
    expect(runtime.snapshot().cell(sheetId, point)?.value).toBe("1.234,5");
    await commit({kind: "workbook.setSettings", settings: {decimalSeparator: ",", thousandsSeparator: "."}});
    return current => expect(current.snapshot().cell(sheetId, point)).toMatchObject({input: "1.234,5", value: "1.234,5"});
  });
});

it("preserves committed date semantics when locale settings change", async () => {
  await withRuntime(async (runtime, commit) => {
    await commit(write("2/1/2024")); await commit(write("=SUM(1,2)", 1));
    expect(runtime.snapshot().cell(sheetId, point)?.value).toEqual({kind: "number", value: 45323});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.input).toBe("=SUM(1,2)");
    await commit({kind: "workbook.setSettings", settings: {locale: "fr-FR"}});
    return current => {
      expect(current.snapshot().settings.locale).toBe("fr-FR");
      expect(current.snapshot().cell(sheetId, point)?.value).toEqual({kind: "number", value: 45323});
      expect(current.snapshot().cellEditorInput(sheetId, point)).toBe("1/2/2024");
      expect(current.snapshot().cell(sheetId, {row: 0, col: 1})).toMatchObject({input: "=SUM(1,2)", value: {kind: "number", value: 3}});
    };
  });
});

it("keeps function language on auto until explicitly overridden", async () => {
  await withRuntime(async (runtime, commit) => {
    await commit(write("TRUE"));
    await commit({kind: "workbook.setSettings", settings: {locale: "fr-FR"}});
    expect(runtime.snapshot().settings).toMatchObject({locale: "fr-FR", functionLanguage: ""});
    expect(runtime.snapshot().cellEditorInput(sheetId, point)).toBe("VRAI");
    await commit({kind: "workbook.setSettings", settings: {functionLanguage: "fr"}});
    return current => {
      expect(current.snapshot().settings.functionLanguage).toBe("fr");
      expect(current.snapshot().cellEditorInput(sheetId, point)).toBe("VRAI");
    };
  });
});

it("preserves space thousands separators in settings", async () => {
  await withRuntime(async (_runtime, commit) => {
    await commit({kind: "workbook.setSettings", settings: {decimalSeparator: ",", thousandsSeparator: " "}});
    await commit(write("1 234,5"));
    return current => {
      expect(current.snapshot().settings.thousandsSeparator).toBe(" ");
      expect(current.snapshot().cell(sheetId, point)?.value).toEqual({kind: "number", value: 1234.5});
    };
  });
});

async function withRuntime(run: (runtime: Runtime, commit: (command: WorkbookCommand) => Promise<void>) => Promise<(runtime: Runtime) => void>) {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, settings: {locale: "en-US"}, formulaFunctionPacks: [aggregates]}, () => {});
  try {
    const check = await run(runtime, async command => {
      const before = runtime.snapshot().document(), result = await runtime.execute(command);
      expect(result.status).toBe("committed");
      if (result.status !== "committed") throw new Error("Expected settings/input edit");
      const after = runtime.snapshot().document();
      await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
      await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    });
    check(runtime);
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    const loaded = loadWorkbookRuntime(document, {formulaFunctionPacks: [aggregates]}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error("Expected settings reload");
    try {expect(loaded.runtime.snapshot().document()).toEqual(document); check(loaded.runtime);}
    finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
}
