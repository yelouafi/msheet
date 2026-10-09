import test from "node:test";
import assert from "node:assert/strict";
import {lintSource} from "./lint-tests.mjs";

const lint = (code, file = "/r/a.test.ts", readFile = () => undefined) => lintSource(file, code, {readFile}).map(f => `${f.line}:${f.rule}`);

test("vacuous-every flags every() asserted true without a size/content check", () => {
  assert.deepEqual(lint(`it("x", () => {\n expect(m.options.every(o => !o.enabled)).toBe(true);\n});`), ["2:vacuous-every"]);
  assert.deepEqual(lint(`it("x", () => {\n expect(m.options.some(o => o.enabled)).toBe(false);\n});`), ["2:vacuous-every"]);
  assert.deepEqual(lint(`it("x", () => {\n expect(m.options.every(o => o.ok)).not.toBe(false);\n});`), ["2:vacuous-every"]);
});
test("vacuous-every accepts a guard on the same receiver", () => {
  assert.deepEqual(lint(`it("x", () => {\n expect(m.options).toHaveLength(2);\n expect(m.options.every(o => o.ok)).toBe(true);\n});`), []);
  assert.deepEqual(lint(`it("x", () => {\n expect(m.options.length).toBe(2);\n expect(m.options.every(o => o.ok)).toBe(true);\n});`), []);
  assert.deepEqual(lint(`it("x", () => {\n expect(m.options.map(o => o.id)).toEqual(["a"]);\n expect(m.options.every(o => o.ok)).toBe(true);\n});`), []);
});
test("vacuous-every: two every() over one receiver do not guard each other", () => {
  assert.deepEqual(lint(`it("x", () => {\n expect(m.o.every(a => a.x)).toBe(true);\n expect(m.o.every(a => a.y)).toBe(true);\n});`), ["2:vacuous-every", "3:vacuous-every"]);
});
test("vacuous-every ignores absence checks, getAll queries and unrelated predicates", () => {
  assert.deepEqual(lint(`it("x", () => {\n expect(calls.some(c => c[0] === "a")).toBe(false);\n expect(m.o.some(o => o.enabled)).toBe(true);\n expect(within(c).getAllByRole("x").every(b => b.ok)).toBe(true);\n});`), []);
});
test("spy-only flags tests that only count mock calls", () => {
  assert.deepEqual(lint(`it("x", () => {\n const f = vi.fn();\n run(f);\n expect(f).toHaveBeenCalledTimes(1);\n expect(g).not.toHaveBeenCalled();\n});`), ["1:spy-only"]);
});
test("spy-only accepts argument checks or value assertions", () => {
  assert.deepEqual(lint(`it("x", () => {\n expect(f).toHaveBeenCalledWith(1);\n});`), []);
  assert.deepEqual(lint(`it("x", () => {\n expect(f).toHaveBeenCalledTimes(1);\n expect(state).toBe(2);\n});`), []);
  assert.deepEqual(lint(`it("x", () => {\n expect(f).toHaveBeenCalledTimes(1);\n assertState(state);\n});`), []);
});
test("no-assertion flags tests without expect/assert", () => {
  assert.deepEqual(lint(`it("x", () => {\n run();\n});`), ["1:no-assertion"]);
  assert.deepEqual(lint(`test("x", async () => { await go(); });`), ["1:no-assertion"]);
});
test("no-assertion follows assertion helpers", () => {
  assert.deepEqual(lint(`it("x", () => { expectOk(run()); });`), []);
  assert.deepEqual(lint(`it("x", () => { h.verifyState(); });`), []);
  assert.deepEqual(lint(`function helper(v) { expect(v).toBe(1); }\nfunction outer(v) { helper(v); }\nit("x", () => { outer(1); });`), []);
  assert.deepEqual(lint(`function helper(v) { return v; }\nit("x", () => { helper(1); });`), ["2:no-assertion"]);
  assert.deepEqual(lint(`describe("s", () => { it.each([1])("x %s", v => { assert.equal(v, 1); }); });`), []);
});
test("no-assertion follows helpers imported from relative modules and parameter callbacks", () => {
  const readFile = file => file.endsWith("/helpers.ts") ? `export function exercise(v) { expect(v).toBe(1); }` : undefined;
  assert.deepEqual(lint(`import {exercise} from "./helpers";\nit("x", () => { exercise(1); });`, "/r/a.test.ts", readFile), []);
  assert.deepEqual(lint(`import {other} from "./helpers";\nit("x", () => { other(1); });`, "/r/a.test.ts", readFile), ["2:no-assertion"]);
  assert.deepEqual(lint(`function each(run) { it("x", () => { run(1); }); }`), []);
});
test("no-assertion skips external-tests validators and it.todo bodies", () => {
  assert.deepEqual(lint(`it("x", async () => { await run("dotnet"); });`, "/r/packages/x/external-tests/a.test.ts"), []);
});
test("dead-legacy-mock flags mocks of the removed workbook module only", () => {
  assert.deepEqual(lint(`vi.mock("@msheet/workbook", () => {throw Error("Use current");});\nvi.mock("@msheet/session", () => {throw Error("x");});\nvi.mock("@msheet/workbook-runtime", () => ({}));`), ["1:dead-legacy-mock"]);
  assert.deepEqual(lint(`vi.mock("@msheet/workbook/internal", () => ({}));`), ["1:dead-legacy-mock"]);
});
test("focused-or-skipped flags .only .skip .todo and x/f aliases", () => {
  assert.deepEqual(lint(`it.only("a", () => { expect(1).toBe(1); });\ndescribe.skip("b", () => {});\nit.todo("c");\nxit("d", () => { expect(1).toBe(1); });\nfit("e", () => { expect(1).toBe(1); });`),
    ["1:focused-or-skipped", "2:focused-or-skipped", "3:focused-or-skipped", "4:focused-or-skipped", "5:focused-or-skipped"]);
  assert.deepEqual(lint(`const f = fit(container, 310, 12);\nit.skipIf(cond)("a", () => { expect(1).toBe(1); });`), []);
});
test("a disable comment with a reason on the preceding line silences the rule", () => {
  assert.deepEqual(lint(`it("x", () => {\n // lint-tests-disable vacuous-every: collection is checked by the snapshot above\n expect(m.o.every(a => a.x)).toBe(true);\n});`), []);
  assert.deepEqual(lint(`// lint-tests-disable no-assertion: smoke test, must not throw\nit("x", () => { run(); });`), []);
});
test("a disable comment without a reason is itself a finding", () => {
  assert.deepEqual(lint(`it("x", () => {\n // lint-tests-disable vacuous-every\n expect(m.o.every(a => a.x)).toBe(true);\n});`), ["2:disable-needs-reason", "3:vacuous-every"]);
});
test("a disable comment for a different rule does not silence", () => {
  assert.deepEqual(lint(`// lint-tests-disable spy-only: reason\nit("x", () => { run(); });`), ["2:no-assertion"]);
});

const one = (assertion) => lint(`it("x", () => {\n ${assertion}\n});`);
test("unary-negated every/some follow the truth table", () => {
  // every(p) is true on empty; some(p) is false on empty. `!` flips the call's outcome.
  assert.deepEqual(one("expect(!m.o.every(o => o.ok)).toBe(true);"), []);       // some element fails: needs elements
  assert.deepEqual(one("expect(!m.o.every(o => o.ok)).toBe(false);"), ["2:vacuous-every"]);
  assert.deepEqual(one("expect(!m.o.every(o => o.ok)).toBeFalsy();"), ["2:vacuous-every"]);
  assert.deepEqual(one("expect(!m.o.some(o => o.on)).toBe(true);"), ["2:vacuous-every"]);   // no element on: holds on empty
  assert.deepEqual(one("expect(!m.o.some(o => o.on)).toBe(false);"), []);       // some element is on: needs elements
  assert.deepEqual(one("expect(!m.o.some(o => o.on)).toBeTruthy();"), ["2:vacuous-every"]);
  assert.deepEqual(one("expect(m.o.every(o => o.ok)).toBe(true);"), ["2:vacuous-every"]);
  assert.deepEqual(one("expect(m.o.every(o => o.ok)).toBe(false);"), []);
  assert.deepEqual(one("expect(m.o.some(o => o.on)).toBe(false);"), ["2:vacuous-every"]);
  assert.deepEqual(one("expect(m.o.some(o => o.on)).toBe(true);"), []);
});
test("vacuous-every: guards that allow an empty collection do not suppress", () => {
  const every = "expect(m.o.every(o => o.ok)).toBe(true);";
  for (const weak of ["expect(m.o).toBeDefined();", "expect(m.o).toBeTruthy();", "expect(m.o).not.toBeNull();", "expect(m.o.length).toBe(0);",
    "expect(m.o.length).toBeGreaterThanOrEqual(0);", "expect(m.o).toEqual([]);", "expect(m.o).toHaveLength(0);", "expect(m.o.map(o => o.id)).toEqual([]);"]) {
    assert.deepEqual(one(`${weak}\n ${every}`), ["3:vacuous-every"], weak);
  }
});
test("vacuous-every: guards that imply a non-empty collection suppress", () => {
  const every = "expect(m.o.every(o => o.ok)).toBe(true);";
  for (const strong of ["expect(m.o).toHaveLength(2);", "expect(m.o.length).toBeGreaterThan(0);", "expect(m.o.length).toBe(3);", "expect(m.o.length).toBeGreaterThanOrEqual(1);",
    "expect(m.o).toEqual([1]);", "expect(m.o).toStrictEqual([{a: 1}]);", "expect(m.o).toContain(1);", "expect(m.o).toContainEqual({a: 1});",
    "expect(m.o).not.toHaveLength(0);", "expect(m.o).not.toEqual([]);", "expect(m.o.filter(o => o.ok).length).toBe(1);", "expect(m.o.map(o => o.id)).toEqual([\"a\"]);"]) {
    assert.deepEqual(one(`${strong}\n ${every}`), [], strong);
  }
});
test("no-assertion: an assertion in a closure that never runs does not count", () => {
  assert.deepEqual(lint(`it("x", () => {\n const check = () => { expect(1).toBe(1); };\n});`), ["1:no-assertion"]);
  assert.deepEqual(lint(`it("x", () => {\n () => { expect(1).toBe(1); };\n});`), ["1:no-assertion"]);
  assert.deepEqual(lint(`it("x", () => {\n const check = () => { expect(1).toBe(1); };\n check();\n});`), []);
  assert.deepEqual(lint(`it("x", async () => {\n await waitFor(() => { expect(1).toBe(1); });\n});`), []);
  assert.deepEqual(lint(`it("x", () => {\n [1].forEach(v => expect(v).toBe(1));\n});`), []);
});
test("no-assertion: a local helper must really assert; name match alone is not enough", () => {
  assert.deepEqual(lint(`function expectReady(v) { return v; }\nit("x", () => { expectReady(1); });`), ["2:no-assertion"]);
  assert.deepEqual(lint(`const assertState = v => v;\nit("x", () => { assertState(1); });`), ["2:no-assertion"]);
  assert.deepEqual(lint(`function expectReady(v) { expect(v).toBe(1); }\nit("x", () => { expectReady(1); });`), []);
  assert.deepEqual(lint(`function expectReady(v) { const f = () => expect(v).toBe(1); }\nit("x", () => { expectReady(1); });`), ["2:no-assertion"]);
});
