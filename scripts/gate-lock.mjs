import {mkdirSync, readFileSync, rmSync, writeFileSync} from "node:fs";
import {join} from "node:path";
import {root} from "./workspaces.mjs";

// One heavy verification run (L2 gate, mutation, L3 milestone run) at a time on
// this machine, across agents and worktrees: a second run waits instead of
// competing for the CPU. Child scripts inherit the lock through the environment.
const LOCK_ENV = "MSHEET_GATE_LOCK_HELD";

function lockDir() {
  if (process.env.MSHEET_GATE_LOCK_DIR) return process.env.MSHEET_GATE_LOCK_DIR;
  // The shared git directory, so worktrees of this repository share one lock.
  try {
    const common = readFileSync(join(root, ".git"), "utf8").match(/^gitdir: (.*)$/m)?.[1];
    if (common) return join(common.replace(/\/worktrees\/[^/]+\/?$/, ""), "msheet-gate.lock");
  } catch {}
  return join(root, ".git", "msheet-gate.lock");
}

const alive = pid => { try { process.kill(pid, 0); return true; } catch (error) { return error.code === "EPERM"; } };
const sleep = ms => new Promise(resolve => setTimeout(resolve, ms));

export async function withGateLock(label, fn, {pollMs = 5000, log = console.log} = {}) {
  if (process.env[LOCK_ENV]) return fn();
  const dir = lockDir(), owner = join(dir, "owner.json");
  let announced = false;
  for (;;) {
    try {
      mkdirSync(dir);
      writeFileSync(owner, JSON.stringify({pid: process.pid, label, cwd: root, since: new Date().toISOString()}));
      break;
    } catch (error) {
      if (error.code !== "EEXIST") throw error;
      let holder = null;
      try { holder = JSON.parse(readFileSync(owner, "utf8")); } catch {}
      if (holder && !alive(holder.pid)) { rmSync(dir, {recursive: true, force: true}); continue; }
      if (!announced) { log(`gate lock: waiting for ${holder ? `${holder.label} (pid ${holder.pid}, ${holder.cwd})` : "another run"}...`); announced = true; }
      await sleep(pollMs);
    }
  }
  const release = () => { try { if (JSON.parse(readFileSync(owner, "utf8")).pid === process.pid) rmSync(dir, {recursive: true, force: true}); } catch {} };
  process.on("exit", release);
  process.env[LOCK_ENV] = "1";
  try { return await fn(); } finally { delete process.env[LOCK_ENV]; release(); process.off("exit", release); }
}
