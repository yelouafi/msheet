import {test} from "bun:test";
import {origin, captureFailure, ensureWebviewTmpDir} from "./harness";
import {pivotCalculationScenarios} from "./workbook-pivot-calculation-behavior";
for (const [name, exercise] of pivotCalculationScenarios) test(name, async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {await exercise(view, origin);} catch (error) {await captureFailure(view, `pivot-calculation-${exercise.name}`); throw error;}
}, 60_000);
