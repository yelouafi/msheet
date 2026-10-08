import {expect, it} from "vitest";
import {resolveCurrencySymbol} from "@msheet/core/locale-settings";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand, type WorkbookDocument} from "../index";

it("preserves the configured currency symbol in settings", async () => {
  await checkSettings({}, {currencySymbol: "€"}, current => expect(current.snapshot().settings.currencySymbol).toBe("€"));
});

it("preserves an empty currency symbol as an auto-locale setting", async () => {
  await checkSettings({}, {locale: "fr-FR", currencySymbol: ""}, current => {
    const settings = current.snapshot().settings;
    expect(settings.currencySymbol).toBe("");
    expect(resolveCurrencySymbol(settings.locale, settings.currencySymbol)).toBe("€");
  });
});

it("persists locale with the document settings", async () => {
  await checkSettings({locale: "en-US"}, {locale: "fr-FR"}, current => expect(current.snapshot().settings.locale).toBe("fr-FR"));
});

it("persists function language with the document settings", async () => {
  await checkSettings({locale: "fr-FR"}, {functionLanguage: "en"}, current => expect(current.snapshot().settings.functionLanguage).toBe("en"));
});

it("persists custom colors with the document", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  const saved: {document?: WorkbookDocument} = {};
  runtime.subscribe(commit => {saved.document = JSON.parse(JSON.stringify(commit.after.document()));});
  try {
    for (const color of ["#123456", "#abcdef", "#123456"]) {
      await commitAndRestore(runtime, {kind: "workbook.rememberColor", color});
    }
    expect(runtime.snapshot().customColors).toEqual(["#123456", "#abcdef"]);
    expect(saved.document?.customColors).toEqual(["#123456", "#abcdef"]);
    await checkReload(saved.document, current => expect(current.snapshot().customColors).toEqual(["#123456", "#abcdef"]));
  } finally {runtime.dispose();}
});

it("rehydrates committed scalar semantics without reparsing old locale text", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, settings: {locale: "en-US"}}, () => {}), sheetId = "sheet-1";
  try {
    for (const [col, input] of ["2/1/2024", "20%"].entries())
      await commitAndRestore(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col, input}]});
    const saved = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    await checkReload(saved, async current => {
      // Host overrides become an explicit command after validated loading.
      await commitAndRestore(current, {kind: "workbook.setSettings", settings: {locale: "fr-FR"}});
      expect(current.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 45323});
      expect(current.snapshot().cellEditorInput(sheetId, {row: 0, col: 0})).toBe("1/2/2024");
      expect(current.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 0.2});
      expect(current.snapshot().cellEditorInput(sheetId, {row: 0, col: 1})).toBe("20%");
    });
  } finally {runtime.dispose();}
});

type Settings = NonNullable<Parameters<typeof createWorkbookRuntime>[0]>["settings"];
async function checkSettings(initial: Settings, settings: Extract<WorkbookCommand, {kind: "workbook.setSettings"}>["settings"], check: (runtime: WorkbookRuntime) => void) {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, settings: initial}, () => {});
  const saved: {document?: WorkbookDocument} = {};
  runtime.subscribe(commit => {saved.document = JSON.parse(JSON.stringify(commit.after.document()));});
  try {
    await commitAndRestore(runtime, {kind: "workbook.setSettings", settings});
    check(runtime);
    expect(saved.document?.settings).toMatchObject(settings);
    await checkReload(saved.document, check);
  } finally {runtime.dispose();}
}

async function commitAndRestore(runtime: WorkbookRuntime, command: WorkbookCommand, status: "committed" | "unchanged" = "committed") {
  const before = runtime.snapshot(), result = await runtime.execute(command);
  expect(result.status).toBe(status);
  if (result.status === "committed") {
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } else expect(runtime.snapshot()).toBe(before);
}

async function checkReload(document: unknown, check: (runtime: WorkbookRuntime) => void | Promise<void>) {
  const loaded = loadWorkbookRuntime(document, {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error("Expected durable settings reload");
  try {expect(loaded.runtime.snapshot().document()).toEqual(document); await check(loaded.runtime);}
  finally {loaded.runtime.dispose();}
}
