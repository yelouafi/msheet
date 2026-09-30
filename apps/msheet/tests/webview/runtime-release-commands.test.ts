import {validationCommandScenarios, validationRuleScenarios, validationEditorScenarios} from "./workbook-validation-commands-behavior";
import {exerciseProtectedLaneDelete, exerciseRichCopyMove, exerciseRichInsertCut, exerciseRichInsertCopy, exerciseRejectedRichCopy, exerciseRichDelete, exerciseGuardedRichDelete, exerciseStaleRichCut} from "./workbook-rich-clipboard-behavior";
import {exerciseLinkedStructuralHistory} from "./workbook-structural-integrity-behavior";
import {afterAll, beforeAll, test} from "bun:test";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";
import {exerciseTextToColumnsDestination} from "./workbook-text-to-columns-behavior";
import {exerciseCombinedSplitPanes} from "./workbook-split-panes-behavior";
import {exercisePageLayoutEditing} from "./workbook-page-layout-behavior";
import {exerciseFillCommands} from "./workbook-fill-behavior";
import {contextMenuScenarios, exerciseCellContextMenu} from "./workbook-context-menu-behavior";
let server: Awaited<ReturnType<typeof startCompiledWorkbookServer>>;
beforeAll(async () => {server = await startCompiledWorkbookServer();});
afterAll(() => server?.server.stop(true));
for (const [name, exercise] of [["deletes within openly editable protected lanes with history and reload", exerciseProtectedLaneDelete], ["deletes rich cells up and left with exact history and clipboard reuse", exerciseRichDelete], ["preserves guarded deletion state", exerciseGuardedRichDelete], ["disables insertion from a stale cut source", exerciseStaleRichCut], ["preserves the captured rich source after rejected insertion", exerciseRejectedRichCopy], ["reuses rich copied cells with independent comment identities and exact history", exerciseRichInsertCopy], ["preserves rich cells through copy, cut and history", exerciseRichCopyMove], ["inserts rich cut cells into a shifted lane", exerciseRichInsertCut], ["preserves linked references, names and merges through row insertion and history", exerciseLinkedStructuralHistory], ["fills through shortcuts, series dialog, and context menu", exerciseFillCommands], ["previews quoted Text to Columns at a separate destination with exact history", exerciseTextToColumnsDestination], ["retains combined split scrolling across sheet switches and resets new workbooks", exerciseCombinedSplitPanes], ["preserves active editing and print settings across page-layout modes", exercisePageLayoutEditing], ...contextMenuScenarios, ...validationCommandScenarios, ...validationRuleScenarios, ...validationEditorScenarios] as const)
  test(`compiled commands: ${name}`, async () => {
    await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
    await exercise(view, server.origin);
  }, 30_000);

// WebKit's driver did not deliver Enter to the focused page; retain its command
// scenarios above and use Chrome for the additional native key path.
test("compiled context menu activates Paste Special with native Enter", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, backend: {type: "chrome", url: false}, dataStore: "ephemeral"});
  await view.navigate("about:blank");
  await view.cdp("Storage.clearDataForOrigin", {origin: server.origin, storageTypes: "all"});
  await exerciseCellContextMenu(view, server.origin, true);
}, 30_000);
