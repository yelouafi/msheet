import test from "node:test";
import assert from "node:assert/strict";
import {mkdtempSync, mkdirSync, writeFileSync, existsSync} from "node:fs";
import {tmpdir} from "node:os";
import {join} from "node:path";
import {withGateLock} from "./gate-lock.mjs";

// Tests may run inside a gate that already holds the lock; start from a clean slate.
const fresh = () => { delete process.env.MSHEET_GATE_LOCK_HELD; const dir = join(mkdtempSync(join(tmpdir(), "gate-")), "lock"); process.env.MSHEET_GATE_LOCK_DIR = dir; return dir; };

test("a second run waits until the first releases the lock", async () => {
  const dir = fresh(), order = [];
  let release;
  const first = withGateLock("first", () => new Promise(resolve => { order.push("first:start"); release = () => { order.push("first:end"); resolve(); }; }), {log: () => {}});
  // Simulate a second process: drop the inherited-lock marker for the competing call.
  delete process.env.MSHEET_GATE_LOCK_HELD;
  const second = withGateLock("second", () => { order.push("second"); }, {pollMs: 10, log: () => {}});
  await new Promise(resolve => setTimeout(resolve, 50));
  assert.deepEqual(order, ["first:start"]);
  release();
  await first; await second;
  assert.deepEqual(order, ["first:start", "first:end", "second"]);
  assert.equal(existsSync(dir), false);
});

test("a lock left by a dead process is recovered", async () => {
  const dir = fresh();
  mkdirSync(dir);
  writeFileSync(join(dir, "owner.json"), JSON.stringify({pid: 2 ** 22 + 12345, label: "dead"}));
  let ran = false;
  await withGateLock("next", () => { ran = true; }, {pollMs: 10, log: () => {}});
  assert.equal(ran, true);
  assert.equal(existsSync(dir), false);
});

test("nested gates in a child of the holder run immediately", async () => {
  fresh();
  const inner = await withGateLock("outer", () => withGateLock("inner", () => "ran", {pollMs: 10, log: () => {}}), {log: () => {}});
  assert.equal(inner, "ran");
});
