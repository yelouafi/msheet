import {test} from "bun:test";
import {captureFailure, ensureWebviewTmpDir, origin} from "./harness";
import {exerciseWorkbookFileLifecycle} from "./workbook-file-lifecycle";

test("gates the everyday create, open, edit, validate, print, save, and reopen lifecycle", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {await exerciseWorkbookFileLifecycle(view, origin);}
  catch (error) {await captureFailure(view, "release-lifecycle-failure"); throw error;}
}, 35_000);
