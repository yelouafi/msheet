import {test} from "bun:test";
import {captureFailure, ensureWebviewTmpDir, origin} from "./harness";
import {exerciseFillCommands} from "./workbook-fill-behavior";
test("fills through real-browser shortcuts, menu dialog, and context menu", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {await exerciseFillCommands(view, origin);}
  catch (error) {await captureFailure(view, "workbook-fill-commands-failure"); throw error;}
}, 30_000);
