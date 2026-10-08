import {test} from "bun:test";
import {captureFailure, ensureWebviewTmpDir, origin} from "./harness";
import {exercisePageLayoutEditing} from "./workbook-page-layout-behavior";
test("switches and persists page-layout modes without disturbing editing", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {await exercisePageLayoutEditing(view, origin);}
  catch (error) {await captureFailure(view, "workbook-page-layout-failure"); throw error;}
}, 30_000);
