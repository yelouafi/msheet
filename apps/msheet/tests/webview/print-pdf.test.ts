import {test} from "bun:test";
import {origin} from "./harness";
import {exercisePrintPdfGeometry} from "./workbook-print-pdf-behavior";
test("matches preview page geometry in real Chrome PDF output", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral", backend: {type: "chrome", url: false}});
  await exercisePrintPdfGeometry(view, origin);
}, 30_000);
