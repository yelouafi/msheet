import {exerciseXlsxWorkbookSemantics} from "./workbook-xlsx-semantics-behavior";
import {exerciseScopedNamedRange} from "./workbook-scoped-name-behavior";
import {exerciseSafeHyperlinks} from "./workbook-safe-hyperlink-behavior";
import {exercisePortableNativeWorkbook} from "./workbook-portable-native-behavior";
import {test} from "bun:test";
import {exercisePrintSetup, exerciseFrozenPrintFocus, exercisePrintTableText, exercisePrintConditionalGraphics, exercisePrintChartSlicer, exercisePrintPivotPalette} from "./workbook-print-preview-behavior";
import {origin, captureFailure, ensureWebviewTmpDir} from "./harness";

for (const [name, exercise, width, height, timeout] of [
  ["previews prepared spreadsheet pages and invokes browser printing", exercisePrintSetup, 1440, 900, 30_000],
  ["keeps print preview accessible and usable with frozen panes", exerciseFrozenPrintFocus, 1280, 800, 20_000],
  ["prints table styles and explicit overflow, clip, and wrap text lanes", exercisePrintTableText, 1440, 900, 20_000],
  ["prints conditional-format data bars and icon sets with hidden values", exercisePrintConditionalGraphics, 1440, 900, 20_000],
  ["prints anchored charts and warns visibly for unsupported slicers", exercisePrintChartSlicer, 1440, 900, 20_000],
  ["prints generated PivotTable results with their semantic palette", exercisePrintPivotPalette, 1440, 900, 20_000],
] as const) test(name, async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width, height, dataStore: "ephemeral"});
  try {await exercise(view, origin);}
  catch (error) {await captureFailure(view, "workbook-print-controls-failure"); throw error;}
}, timeout);

test("downloads, edits, and safely reopens portable native workbooks", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {await exercisePortableNativeWorkbook(view, origin);}
  catch (error) {await captureFailure(view, "workbook-portable-native-failure"); throw error;}
}, 25_000);

test("authors and safely activates hyperlinks in a real browser", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1280, height: 800, dataStore: "ephemeral"});
  try {await exerciseSafeHyperlinks(view, origin);}
  catch (error) {await captureFailure(view, "workbook-safe-hyperlink-failure"); throw error;}
}, 25_000);

test("manages and navigates a worksheet-scoped named range in a real browser", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {await exerciseScopedNamedRange(view, origin);}
  catch (error) {await captureFailure(view, "workbook-scoped-name-failure"); throw error;}
}, 20_000);

test("downloads and safely reopens the XLSX workbook-semantics baseline", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {await exerciseXlsxWorkbookSemantics(view, origin);}
  catch (error) {await captureFailure(view, "workbook-xlsx-semantics-failure"); throw error;}
}, 30_000);
