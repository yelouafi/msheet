import {exerciseXlsxHiddenRows} from "./workbook-xlsx-hidden-rows-behavior";
import {exerciseXlsxWorkbookSemantics} from "./workbook-xlsx-semantics-behavior";
import {exerciseRepeatedAutosave, exerciseDeletedLibrary} from "./workbook-autosave-behavior";
import {exerciseScopedNamedRange} from "./workbook-scoped-name-behavior";
import {exerciseSafeHyperlinks} from "./workbook-safe-hyperlink-behavior";
import {afterAll, beforeAll, test} from "bun:test";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";
import {exercisePortableNativeWorkbook} from "./workbook-portable-native-behavior";
let server: Awaited<ReturnType<typeof startCompiledWorkbookServer>>;
beforeAll(async () => {server = await startCompiledWorkbookServer();});
afterAll(() => server?.server.stop(true));
test("compiled autosave reuses serialization through 150 edits and reload", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await exerciseRepeatedAutosave(view, server.origin);
}, 30_000);
test("compiled portable native download, edit, reopen and rejected-open preservation", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await exercisePortableNativeWorkbook(view, server.origin);
}, 25_000);

test("compiled hyperlink authoring, safe activation and imported unsafe-link rejection", async () => {
  await using view = new Bun.WebView({width: 1280, height: 800, dataStore: "ephemeral"});
  await exerciseSafeHyperlinks(view, server.origin);
}, 25_000);

test("compiled scoped named-range cross-sheet picking, editing, navigation and reload", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await exerciseScopedNamedRange(view, server.origin);
}, 20_000);

test("compiled XLSX semantics, compatibility warning and rejected-open preservation", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await exerciseXlsxWorkbookSemantics(view, server.origin);
}, 30_000);

test("compiled autosave preserves local edits after library deletion without resurrecting deleted records", async () => {
  await using view = new Bun.WebView({width: 1280, height: 800, dataStore: "ephemeral"});
  await exerciseDeletedLibrary(view, server.origin);
}, 20_000);


test("compiled XLSX dependent filters retain manual hiding through autosave and reload", async () => {
  await using view = new Bun.WebView({width: 1280, height: 800, dataStore: "ephemeral"});
  await exerciseXlsxHiddenRows(view, server.origin);
}, 20_000);
