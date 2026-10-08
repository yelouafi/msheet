import {test} from "bun:test";
import {captureFailure, ensureWebviewTmpDir, origin} from "./harness";
import {cleanupScenarios} from "./workbook-cleanup-behavior";
for (const [name, width, exercise] of cleanupScenarios.slice(3)) test(name, async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width, height: 900, dataStore: "ephemeral"});
  try {await exercise(view, origin);}
  catch (error) {await captureFailure(view, "webview-table-remove-duplicates-failure"); throw error;}
}, 25_000);
