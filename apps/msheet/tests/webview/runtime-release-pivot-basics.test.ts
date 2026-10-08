import {afterAll, beforeAll, test} from "bun:test";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";
import {pivotBasicScenarios} from "./workbook-pivot-basics-behavior";
let server: Awaited<ReturnType<typeof startCompiledWorkbookServer>>;
beforeAll(async () => {server = await startCompiledWorkbookServer();});
afterAll(() => server?.server.stop(true));
for (const [name, height, exercise] of pivotBasicScenarios) test(`compiled pivots: ${name}`, async () => {
  await using view = new Bun.WebView({width: 1440, height, dataStore: "ephemeral"});
  await exercise(view, server.origin);
}, 45_000);
