import {exercisePivotCellShiftGuards} from "./workbook-pivot-cell-guard-behavior";
import {afterAll, beforeAll, test} from "bun:test";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";
import {goToScenarios} from "./workbook-go-to-behavior";
import {exerciseGlobalNavigation, exerciseHeldArrowUpdates, exerciseCellShiftHistory, exerciseAutoSumSuggestions, exerciseBasicWorkbookInteractions, exerciseShiftArrowVisibility} from "./workbook-navigation-basics-behavior";
let server: Awaited<ReturnType<typeof startCompiledWorkbookServer>>;
beforeAll(async () => {server = await startCompiledWorkbookServer();});
afterAll(() => server?.server.stop(true));
for (const [name, exercise] of goToScenarios) test(`compiled Go to: ${name}`, async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await exercise(view, server.origin);
}, 30_000);
for (const [name, exercise, width, height, timeout] of [
  ["publishes held-arrow updates throughout repetition", exerciseHeldArrowUpdates, 800, 420, 20_000],
  ["zoom, expanded formula bar and nonmodal Find navigation", exerciseGlobalNavigation, 1440, 900, 20_000],
  ["disables cell shifts within generated PivotTable results", exercisePivotCellShiftGuards, 1280, 760, 30_000],
  ["cell shifts, formula references and saved history", exerciseCellShiftHistory, 1280, 760, 30_000],
  ["AutoSum preview, edit, history, reload and localization", exerciseAutoSumSuggestions, 1280, 760, 30_000],
  ["basic naming, pointer, editing, font formatting and sheet creation", exerciseBasicWorkbookInteractions, 1440, 900, 40_000],
  ["keeps extended selection focus visible", exerciseShiftArrowVisibility, 800, 420, 20_000],
] as const) test(`compiled navigation: ${name}`, async () => {
  await using view = new Bun.WebView({width, height, dataStore: "ephemeral"});
  await exercise(view, server.origin);
}, timeout);
