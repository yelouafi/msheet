import {expect, test} from "bun:test";
import {mkdir, rm} from "node:fs/promises";
import {resolve} from "node:path";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";
import {exerciseMoveRecovery} from "./workbook-move-recovery-behavior";

// Run this file serially: native Cut/Paste uses the shared system clipboard.
test("native Orders cut/paste explains both restrictions and retains partial move history and reload", async () => {
  const output = resolve(import.meta.dir, "../../../../.tmp/usability");
  await mkdir(output, {recursive: true});
  const helper = resolve(output, "move-clipboard-helper"), backup = resolve(output, "move-pasteboard.plist");
  const compile = Bun.spawn(["swiftc", resolve(import.meta.dir, "fixtures/system-clipboard.swift"), "-o", helper], {stdout: "ignore", stderr: "inherit"});
  expect(await compile.exited).toBe(0);
  // The final supported cut starts with these formatted Orders values. Restore only our
  // clipboard content; leave a newer unrelated user/application copy alone.
  const clipboard = async (operation: string) => {
    const child = Bun.spawn([helper, operation, backup, "8.50\t1.70\t10.20"], {stdout: "pipe", stderr: "inherit"});
    const result = (await new Response(child.stdout).text()).trim();
    expect(await child.exited).toBe(0);
    return result;
  };
  await clipboard("save");
  try {
    const {server, origin} = await startCompiledWorkbookServer();
    try {
      await using view = new Bun.WebView({width: 1440, height: 900,
        backend: {type: "chrome", url: false}, dataStore: "ephemeral"});
      await exerciseMoveRecovery(view, origin);
      await clipboard("assert-owned");
    } finally {server.stop(true);}
  } finally {
    expect(["restored", "unchanged"]).toContain(await clipboard("restore"));
    await rm(backup); await rm(helper);
  }
}, 60000);
