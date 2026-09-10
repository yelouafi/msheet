import {afterAll, beforeAll, test} from "bun:test";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";
import {shellTabScenarios, shellGridScenarios} from "./workbook-shell-behavior";
let server: Awaited<ReturnType<typeof startCompiledWorkbookServer>>;
beforeAll(async () => {server = await startCompiledWorkbookServer();});
afterAll(() => server?.server.stop(true));
for (const [name, width, exercise] of [...shellTabScenarios, ...shellGridScenarios]) test(`compiled shell: ${name}`, async () => {
  await using view = new Bun.WebView({width, height: width === 480 ? 720 : 900, dataStore: "ephemeral"});
  await exercise(view, server.origin);
}, 30_000);
