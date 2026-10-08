import {afterAll, beforeAll, test} from "bun:test";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";
import {gridScenarios} from "./workbook-grid-behavior";

// Each release group runs in its own process to bound native WebView lifetime.
let server: Awaited<ReturnType<typeof startCompiledWorkbookServer>>;
beforeAll(async () => {server = await startCompiledWorkbookServer();});
afterAll(() => server?.server.stop(true));

for (const [name, width, height, exercise] of gridScenarios) test(`compiled grid: ${name}`, async () => {
  await using view = new Bun.WebView({width, height, dataStore: "ephemeral"});
  await exercise(view, server.origin);
}, 30_000);
