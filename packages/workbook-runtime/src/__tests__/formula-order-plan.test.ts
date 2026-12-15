import {LocationCodec} from "../internal/location-codec";
import {expect, it} from "vitest";
import {planFormulaOrder, type FormulaLocation} from "../features/formula-order";

it("pauses inside a deep dependency traversal without replaying references or charges", () => {
  const locationCodec = new LocationCodec(["s"]);
  const locations = Array.from({length: 4000}, (_, row) => ({sheetId: "s", row, col: 0}));
  const visited = new Set<number>();
  let edges = 0, pausesDuringTraversal = 0;
  const plan = planFormulaOrder({locationCodec, locations, aliases: new Map(), resolveSheet: () => undefined,
    references: location => {
      expect(visited.has(location.row)).toBe(false);
      visited.add(location.row);
      return location.row === 3999 ? [] : [{sheet: null, top: location.row + 1, bottom: location.row + 1, left: 0, right: 0}];
    }, chargeEdge: () => {edges++;},
  });
  let step = plan.next();
  while (!step.done) {
    if (edges > 0 && edges < 3999) pausesDuringTraversal++;
    step = plan.next();
  }
  expect(pausesDuringTraversal).toBeGreaterThan(10);
  expect(step.value.order).toEqual([...locations].reverse());
  expect(edges).toBe(3999);
  expect(visited.size).toBe(4000);
});

it("pauses while scanning one sparse range and can abandon the scan", () => {
  const locationCodec = new LocationCodec(["s"]);
  const locations = Array.from({length: 1000}, (_, row) => ({sheetId: "s", row, col: 0}));
  const reader: FormulaLocation = {sheetId: "s", row: 1001, col: 0};
  let edges = 0;
  const input = {locationCodec, locations: [reader, ...locations], aliases: new Map(), resolveSheet: () => undefined,
    references: (location: FormulaLocation) => location === reader
      ? [{sheet: null, top: 0, bottom: 999, left: 0, right: 0}] : [],
    chargeEdge: () => {edges++;},
  };
  const plan = planFormulaOrder(input);
  let step = plan.next();
  while (!step.done && edges === 0) step = plan.next();
  expect(step.done).toBe(false);
  expect(edges).toBeGreaterThan(0);
  expect(edges).toBeLessThan(1000);
  const stoppedAt = edges;
  plan.return({order: []});
  expect(plan.next().done).toBe(true);
  expect(edges).toBe(stoppedAt);
  edges = 0;
  const retry = planFormulaOrder(input);
  let result = retry.next();
  while (!result.done) result = retry.next();
  expect(result.value.order).toEqual([...locations, reader]);
  expect(edges).toBe(1000);
});

it("preserves the exact edge-budget failure after suspension", () => {
  const locationCodec = new LocationCodec(["s"]);
  const locations = Array.from({length: 1000}, (_, row) => ({sheetId: "s", row, col: 0}));
  const failure = new Error("dependency budget");
  let edges = 0, pauses = 0;
  const plan = planFormulaOrder({locationCodec, locations, aliases: new Map(), resolveSheet: () => undefined,
    references: location => [{sheet: null, top: location.row, bottom: location.row, left: 0, right: 0}],
    chargeEdge: () => {if (++edges === 300) throw failure;},
  });
  expect(() => {while (!plan.next().done) pauses++;}).toThrow(failure);
  expect(edges).toBe(300);
  expect(pauses).toBeGreaterThan(0);
  expect(plan.next().done).toBe(true);
});

it("prunes disjoint columns in range ordering instead of scanning all formula rows for every reference", () => {
  const locationCodec = new LocationCodec(["s"]);
  const locations = Array.from({length: 1000}, (_, row) => ({sheetId: "s", row, col: 0}));
  let edges = 0, pauses = 0;
  const plan = planFormulaOrder({locationCodec, locations, aliases: new Map(), resolveSheet: () => undefined,
    references: () => [{sheet: null, top: 0, bottom: 999, left: 99, right: 100}],
    chargeEdge: () => {edges++;},
  });
  let step = plan.next();
  while (!step.done) {pauses++; step = plan.next();}
  expect(step.value.order).toEqual(locations);
  expect(edges).toBe(0);
  // Checkpoints account for candidates: the former million-candidate scan
  // yielded thousands of times. Linear setup/traversal stays below this bound.
  expect(pauses).toBeLessThan(100);
});

it("orders a narrow-column range with spill aliases, overridden aliases and large coordinates", () => {
  const locationCodec = new LocationCodec(["s"]);
  const source = {sheetId: "s", row: 2 ** 19, col: 16383};
  const reader = {sheetId: "s", row: 1, col: 1};
  const override = {sheetId: "s", row: 2 ** 19 + 1, col: 16383};
  const unrelated = Array.from({length: 100}, (_, row) => ({sheetId: "s", row: row * 1024, col: 0}));
  let edges = 0;
  const plan = planFormulaOrder({locationCodec, locations: [reader, ...unrelated, source, override],
    aliases: new Map([[locationCodec.key({sheetId: "s", row: 2 ** 19 + 2, col: 16383}), source],
      [locationCodec.key(override), source]]), resolveSheet: () => undefined,
    references: location => location === reader ? [{sheet: null, top: 0, bottom: 1048575, left: 16383, right: 16383}] : [],
    chargeEdge: () => {edges++;},
  });
  let step = plan.next(); while (!step.done) step = plan.next();
  expect(step.value.order.slice(0, 3)).toEqual([source, override, reader]);
  expect(edges).toBe(2);
});
