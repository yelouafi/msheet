import {test} from "bun:test";
import {captureFailure, ensureWebviewTmpDir, origin} from "./harness";
import {chartScenarios} from "./workbook-chart-behavior";
for (const [name, width, height, exercise] of chartScenarios) test(name, async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width, height, dataStore: "ephemeral"});
  try {await exercise(view, origin);}
  catch (error) {await captureFailure(view, `workbook-${exercise.name}`); throw error;}
}, 45_000);
