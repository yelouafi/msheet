import {test} from "bun:test";
import {origin, captureFailure, ensureWebviewTmpDir} from "./harness";
import {exerciseEmbeddedImages} from "./workbook-images-behavior";
test("embedded images decode and persist through deletion and history", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {await exerciseEmbeddedImages(view, origin);}
  catch (error) {await captureFailure(view, "workbook-images"); throw error;}
}, 30_000);
