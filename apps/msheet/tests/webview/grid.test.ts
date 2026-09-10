import {test} from "bun:test";
import {captureFailure, ensureWebviewTmpDir, origin} from "./harness";
import {gridScenarios} from "./workbook-grid-behavior";
for (const [index, [name, width, height, exercise]] of gridScenarios.entries()) test(name, async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width, height, dataStore: "ephemeral"});
  try {await exercise(view, origin);}
  catch (error) {await captureFailure(view, `workbook-grid-${index}-failure`); throw error;}
}, 30_000);
