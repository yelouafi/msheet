import {test} from "bun:test";
import {captureFailure, ensureWebviewTmpDir, origin} from "./harness";
import {exerciseDelimitedTextImport} from "./workbook-delimited-import-behavior";

test("imports selected CSV columns as literal text through history, native download and CSV reimport", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1280, height: 900, backend: {type: "chrome", url: false}, dataStore: "ephemeral"});
  try {await exerciseDelimitedTextImport(view, origin);}
  catch (error) {await captureFailure(view, "delimited-import"); throw error;}
}, 30_000);
