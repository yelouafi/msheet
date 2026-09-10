import {test} from "bun:test";
import {origin, captureFailure, ensureWebviewTmpDir} from "./harness";
import {pivotBasicScenarios} from "./workbook-pivot-basics-behavior";
for (const [name, height, exercise] of pivotBasicScenarios) test(name, async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height, dataStore: "ephemeral"});
  try {await exercise(view, origin);} catch (error) {await captureFailure(view, `pivot-basic-${exercise.name}`); throw error;}
}, 45_000);
