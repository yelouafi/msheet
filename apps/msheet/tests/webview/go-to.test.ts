import {test} from "bun:test";
import {captureFailure, ensureWebviewTmpDir, origin} from "./harness";
import {goToScenarios} from "./workbook-go-to-behavior";
for (const [index, [name, exercise]] of goToScenarios.entries()) test(name, async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {await exercise(view, origin);}
  catch (error) {await captureFailure(view, `workbook-go-to-${index}-failure`); throw error;}
}, 30_000);
