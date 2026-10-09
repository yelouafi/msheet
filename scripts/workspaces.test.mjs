import test from "node:test";
import assert from "node:assert/strict";
import {readWorkspaces, topologicalOrder, withReverseDependents} from "./workspaces.mjs";

const synthetic = edges => ({workspaces: Object.entries(edges).map(([name, dependencies]) => ({name, dependencies}))});

test("a change to grid-layout affects itself, renderer and the app in the real graph", () => {
  const affected = withReverseDependents(readWorkspaces(), ["@msheet/grid-layout"]);
  for (const name of ["@msheet/grid-layout", "@msheet/renderer", "@msheet/app"]) assert.ok(affected.has(name), name);
  assert.ok(!affected.has("@msheet/core"));
});
test("dependents are collected transitively and leaves are untouched", () => {
  const graph = synthetic({"@x/core": [], "@x/mid": ["@x/core"], "@x/top": ["@x/mid"], "@x/other": []});
  assert.deepEqual([...withReverseDependents(graph, ["@x/core"])].sort(), ["@x/core", "@x/mid", "@x/top"]);
  assert.deepEqual([...withReverseDependents(graph, ["@x/mid"])].sort(), ["@x/mid", "@x/top"]);
  assert.deepEqual([...withReverseDependents(graph, [])], []);
});
test("dependency cycles terminate and include every member", () => {
  const graph = synthetic({"@x/a": ["@x/b"], "@x/b": ["@x/a"], "@x/c": ["@x/a"]});
  assert.deepEqual([...withReverseDependents(graph, ["@x/a"])].sort(), ["@x/a", "@x/b", "@x/c"]);
  const cycles = [];
  const order = topologicalOrder(graph, cycles).map(workspace => workspace.name);
  assert.equal(order.length, 3);
  assert.ok(cycles.length > 0);
});
