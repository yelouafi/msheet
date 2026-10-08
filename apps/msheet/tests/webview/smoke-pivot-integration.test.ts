import {test} from "bun:test";
import {origin, captureFailure, ensureWebviewTmpDir} from "./harness";
import {pivotIntegrationScenarios} from "./workbook-pivot-integration-behavior";
for (const [name, exercise] of pivotIntegrationScenarios) test(name, async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width:1440,height:900,dataStore:"ephemeral"});
  try {await exercise(view,origin);} catch(error) {await captureFailure(view,`pivot-integration-${exercise.name}`); throw error;}
},60_000);
