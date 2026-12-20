import {afterAll, beforeAll, test} from "bun:test";
import {mkdir} from "node:fs/promises";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";
import {exerciseWorkbookLibrary, exerciseWorkbookFileReopen} from "./workbook-library-behavior";
import {exerciseEmbeddedImages} from "./workbook-images-behavior";
let server: Awaited<ReturnType<typeof startCompiledWorkbookServer>>;
beforeAll(async () => {
  await mkdir(new URL('../../../../.tmp', import.meta.url), {recursive: true});
  server = await startCompiledWorkbookServer();
});
afterAll(() => server?.server.stop(true));
for (const [name, exercise] of [["workbook library isolation and lifecycle", exerciseWorkbookLibrary],
  ["known file reopen choices", exerciseWorkbookFileReopen],
  ["embedded image decode, deletion, history and reload", exerciseEmbeddedImages]] as const) test(`compiled ${name}`, async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await exercise(view, server.origin);
}, 30_000);
