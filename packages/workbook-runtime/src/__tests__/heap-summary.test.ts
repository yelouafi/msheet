import {expect, it} from "vitest";
import {summarizeHeap, type V8Snapshot} from "../../benchmarks/heap-summary";

it("computes retained sizes without attributing shared or weak descendants to individual owners", () => {
  // root -> A -> A -> leaf; root -> B; A and B share shared; B ->weak dead.
  const snapshot: V8Snapshot = {
    snapshot: {meta: {node_fields: ["type", "name", "self_size", "edge_count"], node_types: [["synthetic", "object"]],
      edge_fields: ["type", "name_or_index", "to_node"], edge_types: [["internal", "weak"]]}},
    strings: ["root", "A", "B", "leaf", "shared", "dead"],
    nodes: [0, 0, 0, 2, 1, 1, 10, 2, 1, 1, 20, 1, 1, 2, 30, 2, 1, 3, 40, 0, 1, 4, 50, 0, 1, 5, 60, 0],
    edges: [0, 0, 4, 0, 0, 12, 0, 0, 8, 0, 0, 20, 0, 0, 16, 0, 0, 20, 1, 0, 24],
  };
  const result = summarizeHeap(snapshot);
  expect(result.totalNodes).toBe(7);
  expect(result.reachableNodes).toBe(6);
  expect(result.reachableSelfBytes).toBe(150);
  expect(result.top).toHaveLength(4);
  expect(result.top).toEqual([
    {shape: "object:A{}", type: "object", count: 2, selfBytes: 30, retainedBytes: 70, largestRetainerBytes: 70},
    {shape: "object:shared{}", type: "object", count: 1, selfBytes: 50, retainedBytes: 50, largestRetainerBytes: 50},
    {shape: "object:leaf{}", type: "object", count: 1, selfBytes: 40, retainedBytes: 40, largestRetainerBytes: 40},
    {shape: "object:B{}", type: "object", count: 1, selfBytes: 30, retainedBytes: 30, largestRetainerBytes: 30},
  ]);
  expect(summarizeHeap(snapshot, 2).top).toHaveLength(2);
});

it("uses own-property names to distinguish ordinary record shapes and settles strong cycles", () => {
  const snapshot: V8Snapshot = {
    snapshot: {meta: {node_fields: ["type", "name", "self_size", "edge_count"], node_types: [["synthetic", "object"]],
      edge_fields: ["type", "name_or_index", "to_node"], edge_types: [["internal", "property"]]}},
    strings: ["root", "Object", "left", "right"],
    nodes: [0, 0, 0, 1, 1, 1, 10, 1, 1, 1, 20, 1], edges: [0, 0, 4, 1, 2, 8, 1, 3, 4],
  };
  const result = summarizeHeap(snapshot);
  expect(result.reachableSelfBytes).toBe(30);
  expect(result.top).toEqual([
    {shape: "object:Object{left}", type: "object", count: 1, selfBytes: 10, retainedBytes: 30, largestRetainerBytes: 30},
    {shape: "object:Object{right}", type: "object", count: 1, selfBytes: 20, retainedBytes: 20, largestRetainerBytes: 20},
  ]);
});
