import {test} from "bun:test";
import {captureFailure, ensureWebviewTmpDir, origin} from "./harness";
import {exercisePivotCellShiftGuards} from "./workbook-pivot-cell-guard-behavior";
import {exerciseAutoSumSuggestions, exerciseBasicWorkbookInteractions, exerciseCellShiftHistory, exerciseGlobalNavigation, exerciseHeldArrowUpdates, exerciseShiftArrowVisibility} from "./workbook-navigation-basics-behavior";

for (const [name, exercise, width, height, timeout] of [
  ["loads the spreadsheet and handles basic real-browser interactions", exerciseBasicWorkbookInteractions, 1440, 900, 40_000],
  ["keeps the shift-arrow selection focus in view", exerciseShiftArrowVisibility, 800, 420, 20_000],
  ["previews, edits, commits, persists, and localizes AutoSum suggestions", exerciseAutoSumSuggestions, 1280, 760, 30_000],
  ["inserts and deletes cells through dialogs and the context menu with persisted history", exerciseCellShiftHistory, 1280, 760, 30_000],
  ["disables insert and delete cell entry points inside a generated PivotTable", exercisePivotCellShiftGuards, 1280, 760, 30_000],
  ["publishes held-arrow navigation throughout the key-repeat run", exerciseHeldArrowUpdates, 800, 420, 20_000],
  ["polishes global spreadsheet navigation in a real browser", exerciseGlobalNavigation, 1440, 900, 20_000],
] as const) test(name, async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width, height, dataStore: "ephemeral"});
  try {await exercise(view, origin);}
  catch (error) {await captureFailure(view, "workbook-navigation-failure"); throw error;}
}, timeout);
