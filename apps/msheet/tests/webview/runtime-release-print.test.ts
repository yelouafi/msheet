import {exercisePrintSetup, exerciseFrozenPrintFocus, exercisePrintTableText, exercisePrintConditionalGraphics, exercisePrintChartSlicer, exercisePrintPivotPalette} from "./workbook-print-preview-behavior";
import {afterAll, beforeAll, test} from "bun:test";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";
import {exercisePrintPdfGeometry} from "./workbook-print-pdf-behavior";
let server: Awaited<ReturnType<typeof startCompiledWorkbookServer>>;
beforeAll(async () => {server = await startCompiledWorkbookServer();});
afterAll(() => server?.server.stop(true));
test("compiled print preview matches real Chrome PDF page geometry and content", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral", backend: {type: "chrome", url: false}});
  await exercisePrintPdfGeometry(view, server.origin);
}, 30_000);

for (const [name, exercise, width, height] of [
  ["authors print areas, repeated titles, breaks and header/footer controls", exercisePrintSetup, 1440, 900],
  ["contains print focus and preserves frozen-sheet data", exerciseFrozenPrintFocus, 1280, 800],
  ["prints table styles and explicit overflow, clip, and wrap text lanes", exercisePrintTableText, 1440, 900],
  ["prints conditional-format data bars and icon sets with hidden values", exercisePrintConditionalGraphics, 1440, 900],
  ["prints anchored charts and warns visibly for unsupported slicers", exercisePrintChartSlicer, 1440, 900],
  ["prints generated PivotTable results with their semantic palette", exercisePrintPivotPalette, 1440, 900],
] as const) test(`compiled print: ${name}`, async () => {
  await using view = new Bun.WebView({width, height, dataStore: "ephemeral"});
  await exercise(view, server.origin);
}, 30_000);
