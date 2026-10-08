import {test} from "bun:test";
import {captureFailure, ensureWebviewTmpDir, origin} from "./harness";
import {exerciseTextToColumnsDestination} from "./workbook-text-to-columns-behavior";
test("previews, validates, persists, and restores Text to Columns in a real browser", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {await exerciseTextToColumnsDestination(view, origin);}
  catch (error) {await captureFailure(view, "workbook-text-to-columns-failure"); throw error;}
}, 30_000);
