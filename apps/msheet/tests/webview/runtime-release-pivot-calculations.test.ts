import {afterAll, beforeAll, test} from "bun:test";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";
import {pivotCalculationScenarios} from "./workbook-pivot-calculation-behavior";
let server: Awaited<ReturnType<typeof startCompiledWorkbookServer>>;
beforeAll(async () => {server = await startCompiledWorkbookServer();});
afterAll(() => server?.server.stop(true));
for (const [name, exercise] of pivotCalculationScenarios) test(`compiled pivots: ${name}`, async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await exercise(view, server.origin);
}, 60_000);
