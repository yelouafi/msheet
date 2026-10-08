import {test} from "bun:test";
import {captureFailure, ensureWebviewTmpDir, origin} from "./harness";
import {exerciseFormulaBarVisibility} from "./workbook-view-behavior";

test("hides and restores the formula bar without losing grid focus or layout", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {await exerciseFormulaBarVisibility(view, origin);}
  catch (error) {await captureFailure(view, "webview-formula-bar-visibility-failure"); throw error;}
}, 20_000);
