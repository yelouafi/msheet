import {test} from "bun:test";
import {captureFailure, ensureWebviewTmpDir, origin} from "./harness";
import {exerciseShowFormulas} from "./workbook-view-behavior";

test("shows formula inputs in cells without changing workbook data", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {await exerciseShowFormulas(view, origin);}
  catch (error) {await captureFailure(view, "webview-show-formulas-failure"); throw error;}
}, 20_000);
