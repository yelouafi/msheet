import {test} from "bun:test";
import {origin, captureFailure, ensureWebviewTmpDir} from "./harness";
import {exerciseRepeatedAutosave} from "./workbook-autosave-behavior";
test("reuses autosave serialization through 150 edits and reloads the final value", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {await exerciseRepeatedAutosave(view, origin);}
  catch (error) {await captureFailure(view, "workbook-autosave-failure"); throw error;}
}, 30_000);
