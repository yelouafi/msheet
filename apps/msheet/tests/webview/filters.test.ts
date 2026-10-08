import {test} from "bun:test";
import {captureFailure, ensureWebviewTmpDir, origin} from "./harness";
import {filterNavigationScenarios, filterApplyScenarios} from "./workbook-filter-behavior";
for (const [index, [name, exercise]] of [...filterNavigationScenarios, ...filterApplyScenarios].entries()) test(name, async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {await exercise(view, origin);}
  catch (error) {await captureFailure(view, `workbook-filter-navigation-${index}-failure`); throw error;}
}, 25_000);
