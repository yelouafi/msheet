import {validationEditorScenarios} from "./workbook-validation-commands-behavior";
import {test} from "bun:test";
import {origin, captureFailure, ensureWebviewTmpDir} from "./harness";

for (const [name, exercise] of validationEditorScenarios) test(name, async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {await exercise(view, origin);}
  catch (error) {await captureFailure(view, "workbook-validation-editor-failure"); throw error;}
}, 30_000);
