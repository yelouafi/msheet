import {test} from "bun:test";
import {captureFailure, ensureWebviewTmpDir, origin} from "./harness";
import {shellTabScenarios, shellGridScenarios} from "./workbook-shell-behavior";
for (const [name, width, exercise] of [...shellTabScenarios, ...shellGridScenarios]) test(name, async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width, height: width === 480 ? 720 : 900, dataStore: "ephemeral"});
  try {await exercise(view, origin);}
  catch (error) {await captureFailure(view, `workbook-shell-${exercise.name}`); throw error;}
}, 30_000);
