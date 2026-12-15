import {LocationCodec} from "../internal/location-codec";
import {expect, it} from "vitest";
import {orderFormulas, planFormulaOrder, type FormulaLocation} from "../features/formula-order";
import type {FormulaReference} from "../model/formula-program";

const point = (row: number, col = 0, sheet: string | null = null): FormulaReference => ({sheet, top: row, bottom: row, left: col, right: col});

it("keeps first coordinate position and last object, charging duplicate/self/completed edges exactly once per owner including ID zero", () => {
  const locationCodec = new LocationCodec(["S", "T", 'S,\"💠']);
  const old = {sheetId: "S", row: 0, col: 0}, replacement = {...old}, reader = {sheetId: "S", row: 1, col: 0};
  const events: string[] = []; let formula = 0;
  const result = orderFormulas({locationCodec, locations: [old, reader, replacement], aliases: new Map(), resolveSheet: () => undefined,
    beginFormula: () => {
      const id = formula++; events.push(`begin:${id}`);
      return work => {events.push(`enter:${id}`); try {return work();} finally {events.push(`leave:${id}`);}};
    },
    references: location => {
      expect(location).not.toBe(old); events.push(location === replacement ? "references:replacement" : "references:reader");
      return [point(0), point(0)];
    }, chargeEdge: () => {events.push("edge");},
  });
  expect(result.order).toHaveLength(2); expect(result.order[0]).toBe(replacement); expect(result.order[1]).toBe(reader);
  expect(events).toEqual([
    "begin:0", "enter:0", "references:replacement", "leave:0", "enter:0", "edge", "leave:0",
    "begin:1", "enter:1", "references:reader", "leave:1", "enter:1", "edge", "leave:1",
  ]);
});

it("accepts aliases targeting formula zero, rejects alias chains and absent targets, and keeps authored overrides", () => {
  const locationCodec = new LocationCodec(["S", "T", 'S,\"💠']);
  const anchor = {sheetId: "S", row: 5, col: 0}, alias = {sheetId: "S", row: 6, col: 0};
  const aliasReader = {sheetId: "S", row: 0, col: 0}, chainReader = {sheetId: "S", row: 1, col: 0};
  const overrideReader = {sheetId: "S", row: 2, col: 0}, override = {sheetId: "S", row: 7, col: 0};
  let current: FormulaLocation | undefined; const charged: FormulaLocation[] = [];
  const result = orderFormulas({locationCodec, locations: [anchor, aliasReader, chainReader, overrideReader, override],
    aliases: new Map([[locationCodec.key(alias), anchor], [locationCodec.key({sheetId: "S", row: 8, col: 0}), alias],
      [locationCodec.key({sheetId: "S", row: 9, col: 0}), {sheetId: "missing", row: 0, col: 0}], [locationCodec.key(override), anchor]]),
    resolveSheet: () => undefined,
    references: location => {current = location; return location === aliasReader ? [point(6)]
      : location === chainReader ? [point(8), point(9)] : location === overrideReader ? [point(7)] : [];},
    chargeEdge: () => {charged.push(current!);},
  });
  expect(result.order).toEqual([anchor, aliasReader, chainReader, override, overrideReader]);
  expect(charged).toEqual([aliasReader, overrideReader]);
});

it("queries a range at a spill alias coordinate rather than its distant anchor coordinate", () => {
  const locationCodec = new LocationCodec(["S", "T", 'S,\"💠']);
  const reader = {sheetId: "T", row: 0, col: 0}, anchor = {sheetId: "S", row: 0, col: 0};
  const alias = {sheetId: "S", row: 1048575, col: 16382};
  let edges = 0;
  const result = orderFormulas({locationCodec, locations: [reader, anchor], aliases: new Map([[locationCodec.key(alias), anchor]]),
    resolveSheet: name => name === "S" ? "S" : undefined,
    references: location => location === reader ? [{sheet: "S", top: alias.row - 1, bottom: alias.row, left: alias.col, right: alias.col + 1}] : [],
    chargeEdge: () => {edges++;},
  });
  expect(result.order).toEqual([anchor, reader]); expect(edges).toBe(1);
});

/** Small linear oracle: resolve rectangles against authored/alias coordinates,
 * then recursively walk dependencies in discovery order. No sparse index or IDs. */
function referenceOrder(input: Omit<Parameters<typeof orderFormulas>[0], "references"> & {references: (location: FormulaLocation) => readonly FormulaReference[]}) {
  const locations: FormulaLocation[] = [];
  for (const location of input.locations) {
    const id = locations.findIndex(other => other.sheetId === location.sheetId && other.row === location.row && other.col === location.col);
    if (id < 0) locations.push(location); else locations[id] = location;
  }
  const points = locations.map(owner => ({sheet: owner.sheetId, row: owner.row, col: owner.col, owner}));
  for (const [key, target] of input.aliases) {
    const {sheetId: sheet, row, col} = input.locationCodec.location(key);
    if (locations.some(owner => owner.sheetId === sheet && owner.row === row && owner.col === col)) continue;
    const owner = locations.find(owner => owner.sheetId === target.sheetId && owner.row === target.row && owner.col === target.col);
    if (owner) points.push({sheet, row, col, owner});
  }
  const active: FormulaLocation[] = [], completed: FormulaLocation[] = [], order: FormulaLocation[] = [];
  const referenceCalls: FormulaLocation[] = [], charged: FormulaLocation[] = [];
  function visit(location: FormulaLocation) {
    active.push(location); referenceCalls.push(location);
    const dependencies: FormulaLocation[] = [];
    for (const reference of input.references(location)) {
      const sheet = reference.sheet === null ? location.sheetId : input.resolveSheet(reference.sheet, location.sheetId);
      const matching = points.filter(point => point.sheet === sheet && point.row >= reference.top && point.row <= reference.bottom
        && point.col >= reference.left && point.col <= reference.right).sort((a, b) => a.row - b.row || a.col - b.col);
      for (const point of matching) if (!dependencies.includes(point.owner)) {dependencies.push(point.owner); charged.push(location);}
    }
    for (const dependency of dependencies) if (!active.includes(dependency) && !completed.includes(dependency)) visit(dependency);
    active.pop(); completed.push(location); order.push(location);
  }
  for (const location of locations) if (!completed.includes(location)) visit(location);
  return {order, referenceCalls, charged};
}

it("matches exact object and edge-discovery order against a linear oracle for sparse cross-sheet ranges and cycles", () => {
  const locationCodec = new LocationCodec(["S", "T", 'S,\"💠']);
  let seed = 731;
  const random = (limit: number) => {seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0; return seed % limit;};
  for (let trial = 0; trial < 24; trial++) {
    const locations = Array.from({length: 48}, (_, id) => ({sheetId: id % 2 ? "S" : "T", row: id * 16384, col: id % 7 * 1024}));
    for (let id = locations.length - 1; id > 0; id--) {const other = random(id + 1); [locations[id], locations[other]] = [locations[other], locations[id]];}
    const references = new Map<FormulaLocation, FormulaReference[]>();
    for (const location of locations) {
      const first = locations[random(locations.length)], last = locations[random(locations.length)];
      references.set(location, [point(first.row, first.col, first.sheetId), point(first.row, first.col, first.sheetId),
        {sheet: last.sheetId, top: Math.min(first.row, last.row), bottom: Math.max(first.row, last.row), left: 0, right: 16383},
        point(0, 0, "absent")]);
    }
    const alias = {sheetId: "S", row: 1048575, col: 16382};
    const input = {locationCodec, locations, aliases: new Map([[locationCodec.key(alias), locations[0]]]),
      references: (location: FormulaLocation) => references.get(location)!, resolveSheet: (name: string) => name === "absent" ? undefined : name,
      chargeEdge: () => {},
    };
    const expected = referenceOrder(input), referenceCalls: FormulaLocation[] = [], charged: FormulaLocation[] = [];
    let current: FormulaLocation | undefined;
    const actual = orderFormulas({...input, references: location => {current = location; referenceCalls.push(location); return references.get(location)!;},
      chargeEdge: () => {charged.push(current!);},
    });
    expect(actual.order).toHaveLength(48); expect(charged.length).toBeGreaterThan(48);
    for (let id = 0; id < 48; id++) expect(actual.order[id]).toBe(expected.order[id]);
    expect(referenceCalls).toEqual(expected.referenceCalls); expect(charged).toEqual(expected.charged);
  }
});

it.each(["begin", "reference", "wrapped-edge"])("preserves the exact %s callback failure and closes the planner", phase => {
  const locationCodec = new LocationCodec(["S", "T", 'S,\"💠']);
  const location = {sheetId: "S", row: 0, col: 0}, failure = Error(phase);
  let calls = 0, edges = 0;
  const plan = planFormulaOrder({locationCodec, locations: [location], aliases: new Map(), resolveSheet: () => undefined,
    beginFormula: () => {
      if (phase === "begin") throw failure;
      return work => {if (++calls === 2 && phase === "wrapped-edge") throw failure; return work();};
    },
    references: () => {if (phase === "reference") throw failure; return [point(0)];}, chargeEdge: () => {edges++;},
  });
  expect(() => plan.next()).toThrow(failure); expect(plan.next().done).toBe(true);
  expect(edges).toBe(0); expect(calls).toBe(phase === "begin" ? 0 : phase === "reference" ? 1 : 2);
});

it.each(["return", "throw"])("releases suspended reference arrays on %s while leaving a successful order usable", async method => {
  const locationCodec = new LocationCodec(["S", "T", 'S,\"💠']);
  const v8Module = "node:v8", vmModule = "node:vm", timersModule = "node:timers/promises";
  const {setFlagsFromString} = await import(v8Module), {runInNewContext} = await import(vmModule), {setImmediate: nextJob} = await import(timersModule);
  setFlagsFromString("--expose-gc"); const collect = runInNewContext("gc") as () => void;
  const locations = Array.from({length: 300}, (_, row) => ({sheetId: "S", row, col: 0}));
  let references: WeakRef<object> | undefined, edges = 0;
  const input = {locationCodec, locations, aliases: new Map(), resolveSheet: () => undefined,
    references: (location: FormulaLocation) => {
      const result = location === locations[0] ? [{sheet: null, top: 0, bottom: 299, left: 0, right: 0}] : [];
      if (result.length) references = new WeakRef(result);
      return result;
    }, chargeEdge: () => {edges++;},
  };
  const plan = planFormulaOrder(input);
  let step = plan.next(); while (!step.done && edges === 0) step = plan.next();
  expect(step.done).toBe(false); expect(edges).toBeGreaterThan(0); expect(edges).toBeLessThan(300);
  const stoppedAt = edges;
  if (method === "return") plan.return({order: []}); else expect(() => plan.throw(Error("cancel ordering"))).toThrow("cancel ordering");
  for (let pass = 0; pass < 5; pass++) {await nextJob(); collect();}
  expect(references).toBeDefined(); expect(references!.deref()).toBeUndefined(); expect(plan.next().done).toBe(true); expect(edges).toBe(stoppedAt);
  const result = orderFormulas(input);
  expect(result.order).toHaveLength(300); expect(result.order[0]).toBe(locations[1]); expect(result.order[299]).toBe(locations[0]);
});

it("uses the same alias, deduplication and range discovery order for an indexable reference cursor", () => {
  const locationCodec = new LocationCodec(["S", "T", 'S,\"💠']);
  const owner = {sheetId: "S", row: 0, col: 0}, first = {sheetId: "S", row: 1, col: 0}, second = {sheetId: "T", row: 2, col: 1};
  const references = [point(2, 1, "T"), point(5), point(1), {sheet: null, top: 1, bottom: 5, left: 0, right: 1}, point(0, 0, "unresolved")];
  const events: string[] = [];
  const result = orderFormulas({locationCodec, locations: [owner, first, second], aliases: new Map([[locationCodec.key({sheetId: "S", row: 5, col: 0}), first]]),
    resolveSheet: name => name === "T" ? "T" : undefined,
    references: location => {
      events.push(`references:${location.sheetId}:${location.row}`);
      return location === owner ? {length: references.length, at: index => {events.push(`read:${index}`); return references[index];}} : [];
    }, chargeEdge: () => {events.push("edge");},
    beginFormula: () => work => {events.push("enter"); try {return work();} finally {events.push("leave");}},
  });
  expect(result.order).toEqual([second, first, owner]);
  expect(events).toEqual(["enter", "references:S:0", "leave", "read:0", "enter", "edge", "leave", "read:1", "enter", "edge", "leave",
    "read:2", "read:3", "read:4", "enter", "references:T:2", "leave", "enter", "references:S:1", "leave"]);
});

it("keeps ordering and edge limits independent of arena discovery without allocating absent references", () => {
  const first = {sheetId: 'S,\"💠', row: 0, col: 0}, last = {sheetId: 'S,\"💠', row: 1048575, col: 16382};
  for (const discovery of [[first, last], [last, first]]) {
    const locationCodec = new LocationCodec(["S", "T", 'S,\"💠']);
    for (const location of discovery) locationCodec.key(location);
    let edges = 0;
    const input = {locationCodec, locations: [first, last], aliases: new Map(), resolveSheet: () => undefined,
      references: (location: FormulaLocation) => location === first ? [point(last.row, last.col), point(last.row, last.col), point(100, 100)] : [],
      chargeEdge: () => {if (++edges > 1) throw Error("one edge");},
    };
    expect(orderFormulas(input).order).toEqual([last, first]);
    expect(edges).toBe(1);
    const failure = Error("edge refused");
    expect(() => orderFormulas({...input, chargeEdge: () => {throw failure;}})).toThrow(failure);

  }
});
