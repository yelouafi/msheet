import {afterAll, beforeAll, test} from "bun:test";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";
import {chartScenarios} from "./workbook-chart-behavior";
let server: Awaited<ReturnType<typeof startCompiledWorkbookServer>>;
beforeAll(async () => {server = await startCompiledWorkbookServer();});
afterAll(() => server?.server.stop(true));
for (const [name, width, height, exercise] of chartScenarios) test(`compiled charts: ${name}`, async () => {
  await using view = new Bun.WebView({width, height, dataStore: "ephemeral"});
  await exercise(view, server.origin);
}, 45_000);
