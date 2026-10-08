import {test} from "bun:test";
import {captureFailure, ensureWebviewTmpDir, origin} from "./harness";
import {exerciseLinkedStructuralHistory} from "./workbook-structural-integrity-behavior";

test("preserves linked references through a structural edit and history in a real browser", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {await exerciseLinkedStructuralHistory(view, origin);}
  catch (error) {await captureFailure(view, "webview-structural-integrity-failure"); throw error;}
}, 30_000);
