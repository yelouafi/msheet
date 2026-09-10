import {test} from "bun:test";
import {captureFailure, ensureWebviewTmpDir, origin} from "./harness";
import {exerciseWorksheetHeadings} from "./workbook-view-behavior";

test("hides worksheet headings while preserving cell hit testing and focus", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {await exerciseWorksheetHeadings(view, origin);}
  catch (error) {await captureFailure(view, "webview-worksheet-headings-visibility-failure"); throw error;}
}, 20_000);
