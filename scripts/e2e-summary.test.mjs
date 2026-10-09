import test from "node:test";
import assert from "node:assert/strict";
import {readE2eSummary} from "./e2e-summary.mjs";
import {findFocusedTests} from "./e2e-source.mjs";

const success = "\n 5 pass\n 0 fail\n 54 expect() calls\nRan 5 tests across 1 file. [3.99s]\n";
test("accepts completed suites and retains their evidence counts", () => {
  assert.deepEqual(readE2eSummary(success, 0), {ok: true, code: 0, timedOut: false, passes: 5, skips: 0, failures: 0, filtered: 0, todos: 0, assertions: 54});
});
test("reads colored CI output with the same evidence counts", () => {
  const colored = success.split("\n").map(line => `\u001b[32m${line}\u001b[0m`).join("\n");
  assert.deepEqual(readE2eSummary(colored, 0), readE2eSummary(success, 0));
});
for (const [name, output, code, timedOut] of [
  ["skipped native clipboard coverage", success.replace(" 0 fail", " 2 skip\n 0 fail"), 0],
  ["reported filtered tests", success.replace(" 0 fail", " 3 filtered out\n 0 fail"), 0],
  ["unfinished test.todo", success.replace(" 0 fail", " 1 todo\n 0 fail"), 0],
  ["empty suite", "\n 0 pass\n 0 fail\nRan 0 tests across 1 file. [0.01s]\n", 0],
  ["partial output without completion", success.slice(0, success.indexOf("Ran")), 0],
  ["crash after assertions", success, 1],
  ["terminated browser process", success, null],
  ["timeout despite graceful exit", success, 0, true],
  ["failed assertions", success.replace(" 0 fail", " 1 fail"), 1],
]) test(`rejects ${name}`, () => {assert.equal(readE2eSummary(output, code, timedOut).ok, false);});

test("rejects focused Bun tests even when Bun does not report filtering", () => {
  for (const call of ["test.only('x', () => {})", "test.each([1]).only('x', () => {})", "test['only']('x', () => {})", "describe.only('x', () => {})"])
    assert.deepEqual(findFocusedTests(`import {test, describe} from 'bun:test';\n${call}`), [2]);
  assert.deepEqual(findFocusedTests("import {it as spec} from 'bun:test';\nspec.only('x', () => {})"), [2]);
  assert.deepEqual(findFocusedTests("import * as suite from 'bun:test';\nsuite.test.only('x', () => {})"), [2]);
  assert.deepEqual(findFocusedTests("import {test} from 'bun:test';\nconst identity = <T>(value: T) => value; test.only('x', () => {})"), [2]);
  assert.deepEqual(findFocusedTests("import {test} from 'bun:test';\nconst element = <div />; test.only('x', () => {})", "fixture.tsx"), [2]);
});
test("does not confuse ordinary suites, comments or evaluated source strings with focused tests", () => {
  assert.deepEqual(findFocusedTests("import {test} from 'bun:test';\n// test.only('x')\ntest('all', () => {});\nconst fixture = `test.only('x')`;\nconst record = {only: true}; record.only;"), []);
});
