export interface V8Snapshot {
  snapshot: {meta: {node_fields: string[]; node_types: (string[] | string)[]; edge_fields: string[]; edge_types: (string[] | string)[]}};
  nodes: number[];
  edges: number[];
  strings: string[];
}

/** Strong-edge dominators (Cooper/Harvey/Kennedy). Weak edges are excluded;
 * ephemeron conditional liveness is not reconstructed. Shape groups include
 * constructor names and own property names for ordinary records. */
export function summarizeHeap(snapshot: V8Snapshot, top = 20) {
  const {nodes, edges, strings} = snapshot, meta = snapshot.snapshot.meta;
  const nf = meta.node_fields, ef = meta.edge_fields, nw = nf.length, ew = ef.length;
  const nodeTypes = meta.node_types[nf.indexOf("type")] as string[];
  const edgeTypes = meta.edge_types[ef.indexOf("type")] as string[];
  const nt = nf.indexOf("type"), nn = nf.indexOf("name"), ns = nf.indexOf("self_size"), ne = nf.indexOf("edge_count");
  const et = ef.indexOf("type"), en = ef.indexOf("name_or_index"), to = ef.indexOf("to_node");
  if ([nt, nn, ns, ne, et, en, to].some(index => index < 0)) throw Error("Unsupported V8 snapshot schema");
  const count = nodes.length / nw;
  const starts = new Uint32Array(count + 1), incoming = new Uint32Array(count + 1);
  for (let node = 0; node < count; node++) {
    starts[node + 1] = starts[node]! + nodes[node * nw + ne]! * ew;
    for (let edge = starts[node]!; edge < starts[node + 1]!; edge += ew)
      if (edgeTypes[edges[edge + et]!] !== "weak") incoming[edges[edge + to]! / nw + 1]!++;
  }
  for (let i = 1; i <= count; i++) incoming[i]! += incoming[i - 1]!;
  const predecessors = new Uint32Array(incoming[count]!), cursor = incoming.slice();
  for (let node = 0; node < count; node++)
    for (let edge = starts[node]!; edge < starts[node + 1]!; edge += ew)
      if (edgeTypes[edges[edge + et]!] !== "weak") {
        const target = edges[edge + to]! / nw; predecessors[cursor[target]!++] = node;
      }
  const seen = new Uint8Array(count), stack: number[] = [0], positions: number[] = [starts[0]!], post: number[] = [];
  seen[0] = 1;
  while (stack.length) {
    const node = stack[stack.length - 1]!, edge = positions[positions.length - 1]!;
    if (edge >= starts[node + 1]!) {post.push(node); stack.pop(); positions.pop(); continue;}
    positions[positions.length - 1] = edge + ew;
    const target = edges[edge + to]! / nw;
    if (edgeTypes[edges[edge + et]!] !== "weak" && !seen[target]) {
      seen[target] = 1; stack.push(target); positions.push(starts[target]!);
    }
  }
  const order = post.reverse(), rank = new Uint32Array(count), dominators = new Int32Array(count).fill(-1);
  order.forEach((node, index) => {rank[node] = index;}); dominators[0] = 0;
  const intersect = (left: number, right: number) => {
    while (left !== right) {
      while (rank[left]! > rank[right]!) left = dominators[left]!;
      while (rank[right]! > rank[left]!) right = dominators[right]!;
    }
    return left;
  };
  let changed = true, iterations = 0;
  while (changed) {
    changed = false; iterations++;
    for (let index = 1; index < order.length; index++) {
      const node = order[index]!; let parent = -1;
      for (let at = incoming[node]!; at < incoming[node + 1]!; at++) {
        const predecessor = predecessors[at]!;
        if (dominators[predecessor]! >= 0) parent = parent < 0 ? predecessor : intersect(parent, predecessor);
      }
      if (parent !== dominators[node]) {dominators[node] = parent; changed = true;}
    }
  }
  const retained = new Float64Array(count);
  for (const node of order) retained[node] = nodes[node * nw + ns]!;
  for (let index = order.length - 1; index > 0; index--) {
    const node = order[index]!; retained[dominators[node]!]! += retained[node]!;
  }
  const groups: {shape: string; type: string; count: number; selfBytes: number; retainedBytes: number; largestRetainerBytes: number}[] = [];
  const groupByShape = new Map<string, number>(), nodeGroup = new Uint32Array(count);
  for (const node of order) {
    const type = nodeTypes[nodes[node * nw + nt]!]!, name = strings[nodes[node * nw + nn]!]!;
    let shape = `${type}:${type.includes("string") ? "(strings)" : name}`;
    if (type === "object") {
      const fields: string[] = [];
      for (let edge = starts[node]!; edge < starts[node + 1]!; edge += ew)
        if (edgeTypes[edges[edge + et]!] === "property") fields.push(strings[edges[edge + en]!]!);
      shape += fields.length <= 12 ? `{${fields.sort().join(",")}}` : `{dictionary:${fields.length} properties}`;
    }
    let group = groupByShape.get(shape);
    if (group === undefined) {
      group = groups.length; groupByShape.set(shape, group);
      groups.push({shape, type, count: 0, selfBytes: 0, retainedBytes: 0, largestRetainerBytes: 0});
    }
    nodeGroup[node] = group;
    const summary = groups[group]!; summary.count++; summary.selfBytes += nodes[node * nw + ns]!;
    summary.largestRetainerBytes = Math.max(summary.largestRetainerBytes, retained[node]!);
  }
  // Sum disjoint outermost dominator subtrees within each shape, so a tree of
  // records with the same shape is not counted once for every ancestor. Different
  // shapes can still retain overlapping subtrees; these columns are nonadditive.
  const childStarts = new Uint32Array(count + 1);
  for (let index = 1; index < order.length; index++) childStarts[dominators[order[index]!]! + 1]!++;
  for (let node = 1; node <= count; node++) childStarts[node]! += childStarts[node - 1]!;
  const children = new Uint32Array(order.length - 1), childCursor = childStarts.slice();
  for (let index = 1; index < order.length; index++) {
    const node = order[index]!; children[childCursor[dominators[node]!]!++] = node;
  }
  const active = new Uint32Array(groups.length), events = [0];
  while (events.length) {
    const event = events.pop()!;
    if (event < 0) {active[nodeGroup[-event - 1]!]!--; continue;}
    const group = nodeGroup[event]!;
    if (active[group] === 0) groups[group]!.retainedBytes += retained[event]!;
    active[group]!++; events.push(-event - 1);
    for (let index = childStarts[event]!; index < childStarts[event + 1]!; index++) events.push(children[index]!);
  }
  return {reachableNodes: order.length, totalNodes: count, reachableSelfBytes: retained[0]!, dominatorIterations: iterations,
    top: groups.filter(group => group.type !== "synthetic").sort((a, b) => b.retainedBytes - a.retainedBytes || a.shape.localeCompare(b.shape)).slice(0, top),
    method: "strong-edge dominators; weak edges excluded; same-shape nested retainers deduplicated; retained columns overlap across shapes"};
}
