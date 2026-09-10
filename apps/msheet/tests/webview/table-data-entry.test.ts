import {test} from "bun:test";
import {captureFailure, ensureWebviewTmpDir, origin} from "./harness";
import {tableScenarios} from "./workbook-table-behavior";
for (const [index, [name, exercise]] of tableScenarios.slice(3).entries()) test(name, async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {await exercise(view, origin);}
  catch (error) {await captureFailure(view, `webview-table-data-entry-${index}-failure`); throw error;}
}, 25_000);
