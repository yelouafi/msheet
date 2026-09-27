import assert from "node:assert/strict";
import fs from "node:fs";

// Read a V8-format snapshot, including Bun's conversion from JSC. These are
// reported graph paths, not dominators or proof of exact retained ownership.
const input = process.argv[2];
assert(input, "Usage: node inspect-retained-heap.mjs snapshot.heapsnapshot");
const heap = JSON.parse(fs.readFileSync(input, "utf8"));
const meta = heap.snapshot.meta, nodes = heap.nodes, edges = heap.edges, strings = heap.strings;
const width = meta.node_fields.length, edgeWidth = meta.edge_fields.length;
const field = name => {const i = meta.node_fields.indexOf(name); assert(i >= 0, `Missing node field ${name}`); return i;};
const edgeField = name => {const i = meta.edge_fields.indexOf(name); assert(i >= 0, `Missing edge field ${name}`); return i;};
const nameField = field("name"), typeField = field("type"), sizeField = field("self_size"), countField = field("edge_count");
const edgeType = edgeField("type"), edgeName = edgeField("name_or_index"), edgeTo = edgeField("to_node");
const types = meta.node_types[typeField], edgeTypes = meta.edge_types[edgeType];
assert.equal(nodes.length % width, 0); assert.equal(edges.length % edgeWidth, 0);
const count = nodes.length / width, starts = new Uint32Array(count + 1), groups = new Map();
const name = index => strings[nodes[index * width + nameField]];
const type = index => types[nodes[index * width + typeField]];
const edgeTypeCounts = {};
for (let e = 0; e < edges.length; e += edgeWidth) {
  const kind = edgeTypes[edges[e + edgeType]];
  assert(kind, "Invalid edge type");
  edgeTypeCounts[kind] = (edgeTypeCounts[kind] ?? 0) + 1;
}
let edgeOffset = 0;
for (let index = 0; index < count; index++) {
  starts[index] = edgeOffset;
  edgeOffset += nodes[index * width + countField] * edgeWidth;
  const key = `${type(index)}:${name(index)}`;
  const group = groups.get(key) ?? {name: key, count: 0, shallowBytes: 0};
  group.count++; group.shallowBytes += nodes[index * width + sizeField]; groups.set(key, group);
}
starts[count] = edgeOffset; assert.equal(edgeOffset, edges.length);
const target = offset => {
  const value = edges[offset + edgeTo];
  assert(Number.isInteger(value) && value >= 0 && value < nodes.length && value % width === 0, "Invalid edge target");
  return value / width;
};
const label = offset => ["element", "hidden"].includes(edgeTypes[edges[offset + edgeType]])
  ? String(edges[offset + edgeName]) : strings[edges[offset + edgeName]];
const parent = new Int32Array(count).fill(-1), incoming = new Int32Array(count).fill(-1), queue = [0];
parent[0] = 0;
for (let cursor = 0; cursor < queue.length; cursor++) {
  const from = queue[cursor];
  for (let e = starts[from]; e < starts[from + 1]; e += edgeWidth) {
    const to = target(e);
    if (edgeTypes[edges[e + edgeType]] === "weak" || parent[to] !== -1) continue;
    parent[to] = from; incoming[to] = e; queue.push(to);
  }
}
const anyParent = new Int32Array(count).fill(-1), anyIncoming = new Int32Array(count).fill(-1), anyQueue = [0];
anyParent[0] = 0;
for (let cursor = 0; cursor < anyQueue.length; cursor++) {
  const from = anyQueue[cursor];
  for (let e = starts[from]; e < starts[from + 1]; e += edgeWidth) {
    const to = target(e);
    if (anyParent[to] !== -1) continue;
    anyParent[to] = from; anyIncoming[to] = e; anyQueue.push(to);
  }
}
function path(index, parents = parent, incomingEdges = incoming) {
  if (parents[index] === -1) return null;
  const result = [];
  while (index !== 0 && result.length < 100) {
    const e = incomingEdges[index];
    result.push({edge: label(e), edgeType: edgeTypes[edges[e + edgeType]], node: name(index), nodeType: type(index)});
    index = parents[index];
  }
  result.push({node: name(index), truncated: index !== 0});
  return result.reverse();
}
const objectShapes = new Map();
const markers = {compiled: [], cellRef: [], binaryOp: []};
for (let index = 0; index < count; index++) {
  if (type(index) === "object" && name(index) === "Object") {
    const properties = [];
    for (let e = starts[index]; e < starts[index + 1]; e += edgeWidth) {
      if (edgeTypes[edges[e + edgeType]] === "property") properties.push(label(e));
    }
    const key = properties.sort().join(","), shape = objectShapes.get(key) ?? {properties, count: 0, reportedNonWeakReachable: 0, samplePath: null, reportedOnlyWithWeakEdges: 0, samplePathIncludingWeak: null};
    shape.count++;
    if (parent[index] !== -1) {shape.reportedNonWeakReachable++; shape.samplePath ??= path(index);}
    if (parent[index] === -1 && anyParent[index] !== -1) {
      shape.reportedOnlyWithWeakEdges++;
      shape.samplePathIncludingWeak ??= path(index, anyParent, anyIncoming);
    }
    objectShapes.set(key, shape);
  }
  for (let e = starts[index]; e < starts[index + 1]; e += edgeWidth) {
    if (edgeTypes[edges[e + edgeType]] !== "property") continue;
    const property = label(e), to = target(e), value = name(to);
    if (type(to) !== "string") continue;
    if (property === "kind" && value === "compiled") markers.compiled.push(index);
    if (property === "type" && (value === "cellRef" || value === "binaryOp")) markers[value].push(index);
  }
}
console.log(JSON.stringify({input, nodeCount: count, edgeCount: edges.length / edgeWidth,
  edgeTypeCounts,
  reportedNonWeakReachableNodes: queue.length,
  reportedReachableOnlyWithWeakEdges: anyQueue.length - queue.length,
  nodesWithoutReportedRootPath: count - anyQueue.length,
  limitations: "BFS over reported non-weak edges only; converter/engine semantics may omit or abstract roots. Shallow size is not retained size. Markers match properties, not branded runtime objects. Snapshot generation can collect and change the measured population.",
  largestShallowGroups: [...groups.values()].sort((a, b) => b.shallowBytes - a.shallowBytes).slice(0, 20),
  largestObjectShapes: [...objectShapes.values()].sort((a, b) => b.count - a.count).slice(0, 20),
  markers: Object.fromEntries(Object.entries(markers).map(([key, values]) => [key, {count: values.length,
    reportedNonWeakReachable: values.filter(index => parent[index] !== -1).length,
    samplePaths: values.filter(index => parent[index] !== -1).slice(0, 3).map(path)}])),
  modulePath: path([...Array(count).keys()].find(index => name(index) === "ModuleRecord" && parent[index] !== -1) ?? 0),
}, null, 2));
