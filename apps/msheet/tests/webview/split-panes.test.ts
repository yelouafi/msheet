import {test} from "bun:test";
import {captureFailure, ensureWebviewTmpDir, origin} from "./harness";
import {exerciseCombinedSplitPanes} from "./workbook-split-panes-behavior";
test("renders, scrolls, drags, and persists combined split panes", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {await exerciseCombinedSplitPanes(view, origin);}
  catch (error) {await captureFailure(view, "workbook-split-panes-failure"); throw error;}
}, 30_000);
