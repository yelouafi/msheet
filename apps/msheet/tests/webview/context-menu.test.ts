import {test} from "bun:test";
import {captureFailure, ensureWebviewTmpDir, origin} from "./harness";
import {contextMenuScenarios} from "./workbook-context-menu-behavior";
for (const [index, [name, exercise]] of contextMenuScenarios.entries()) test(name, async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {await exercise(view, origin);}
  catch (error) {await captureFailure(view, `workbook-context-menu-${index}-failure`); throw error;}
}, 30_000);
