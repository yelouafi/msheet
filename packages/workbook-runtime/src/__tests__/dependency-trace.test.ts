import {expect, it} from "vitest";
import {CalculationReads} from "../features/calculation-reads";
import {InitialDependencyProjection, createDependencyProjection} from "../features/initial-dependency-projection";
import {captureDependencies, captureDependencyBatch, readDependencies, dependencyTraceSegments, locatorEntry, traceLocators, isDependencyCapability} from "../internal/dependency-trace";
import {readStoredCell, readUnobservedStoredCell} from "../internal/cell-store";
import {DependencyCellCodec} from "../internal/dependency-cell-codec";
import {equalData} from "../internal/equal-data";
import {detachData} from "../internal/detach-data";
import {ownData} from "../internal/owned-data";
import {InitialReadIndexBuilder, intersectingReads, readIndexPages, isReadIndexPage} from "../internal/read-index";
const owner = {sheetId: "owner", row: Number.MAX_SAFE_INTEGER, col: 2 ** 35};
function finish<T>(plan: Generator<void, T>): T {let step = plan.next(); while (!step.done) step = plan.next(); return step.value;}
function collect(count: number) {
  const reads = new CalculationReads();
  for (let row = 0; row < count; row++) reads.range("values", {sheet: "Missing", top: row, bottom: row, left: 2 ** 35, right: Number.MAX_SAFE_INTEGER});
  return reads;
}
it.each([0, 1, 255, 256, 257, 1025])("seals %i actual reads into exact bounded channels and preserves safe owner coordinates", count => {
  const reads = collect(count).finish(), token = captureDependencies(reads, owner), segments = dependencyTraceSegments(reads);
  expect(segments).toHaveLength(Math.ceil(count / 256));
  expect(segments.map(segment => segment.count)).toEqual(Array.from({length: Math.ceil(count / 256)}, (_, index) => Math.min(256, count - index * 256)));
  expect(segments.reduce((total, segment) => total + segment.bytes, 0)).toBe(count * 55);
  const locators = [...traceLocators(token)]; expect(locators).toHaveLength(count);
  for (const locator of locators) expect(locatorEntry(locator).owner).toEqual(owner);
  const observed = readDependencies(token); expect(observed).toEqual(reads);
  const decoded = readDependencies(token, false); expect(decoded).toEqual(reads); expect(decoded).not.toBe(reads);
  expect(readDependencies(token)).toBe(observed);
});
it("retains full metadata, insertion/dedup/last-write semantics, no-op trace identity and metadata-only range sharing", () => {
  const reads = collect(257);
  reads.range("values", {sheet: "MISSING", top: 0, bottom: 0, left: 2 ** 35, right: Number.MAX_SAFE_INTEGER});
  reads.range("inputs", {sheet: "missing", top: 4, bottom: 9, left: 1, right: 7});
  reads.range("occupancy", {sheet: "missing", top: 4, bottom: 9, left: 1, right: 7});
  reads.visibility("Sheet", 2 ** 35, "hidden"); reads.visibility("Sheet", 9, "filtered");
  reads.table(undefined, "table-sheet"); reads.table("Table1", "table-sheet");
  reads.name(" rate ", "Sheet", "owner"); reads.name("rate", undefined, "owner");
  reads.function("custom", true); reads.function("other", true); reads.function("custom", false);
  const logical = reads.finish(), token = captureDependencies(logical, owner);
  const decoded = readDependencies(token, false);
  expect(decoded.values).toHaveLength(257); expect(decoded.inputs).toHaveLength(1); expect(decoded.occupancy).toHaveLength(1);
  expect(decoded.visibility).toEqual([{sheet: "SHEET", row: 2 ** 35, kind: "hidden"}, {sheet: "SHEET", row: 9, kind: "filtered"}]);
  expect(decoded.tables).toEqual([{name: null, sheetId: "table-sheet"}, {name: "TABLE1", sheetId: "table-sheet"}]);
  expect(decoded.names).toEqual([{name: "RATE", qualifier: "SHEET", sheetId: "owner"}, {name: "RATE", qualifier: null, sheetId: "owner"}]);
  expect(decoded.functions).toEqual([{id: "custom", volatile: false}, {id: "other", volatile: true}]);
  expect(reads.finish(logical)).toBe(logical);
  reads.function("other", false); const changed = reads.finish(logical);
  const changedToken = captureDependencies(changed, owner, logical);
  expect(changedToken).not.toBe(token); expect(readDependencies(changedToken, false).functions[1].volatile).toBe(false);
  const changedSegments = dependencyTraceSegments(changed), previousSegments = dependencyTraceSegments(logical);
  expect(changedSegments).toHaveLength(previousSegments.length);
  for (let index = 0; index < changedSegments.length; index++) expect(changedSegments[index].segment).toBe(previousSegments[index].segment);
});
it("recognizes registered capabilities by identity, preserves detachment and refuses equal marker copies", () => {
  const a = captureDependencies(collect(1).finish(), owner), b = captureDependencies(collect(2).finish(), owner);
  expect(isDependencyCapability(a)).toBe(true); expect(isDependencyCapability({kind: "dependency-trace"})).toBe(false);
  expect(equalData(a, a)).toBe(true); expect(equalData(a, b)).toBe(false); expect(equalData(a, ownData({kind: "dependency-trace"}))).toBe(false);
  expect(detachData(a)).toBe(a);
  const segment = dependencyTraceSegments(readDependencies(a))[0].segment;
  expect(detachData(segment)).toBe(segment); expect(equalData(segment, segment)).toBe(true);
  expect(equalData(segment, dependencyTraceSegments(readDependencies(b))[0].segment)).toBe(false);
});
it("shares initial exact segments across owners in both projections and gives an edited owner fresh channels", () => {
  const builder = new InitialReadIndexBuilder({}), projection = new InitialDependencyProjection("owner", builder);
  for (let row = 0; row < 300; row++) projection.set(row, 0, collect(1).finish());
  const initial = finish(projection.planFinishProjection());
  const segments = new Set<object>();
  for (const change of initial.changes) {
    if (!change.after.present) throw Error("Missing trace");
    const reads = change.after.value; for (const value of dependencyTraceSegments(reads)) segments.add(value.segment);
  }
  expect(segments.size).toBe(2);
  const index = finish(builder.planFinish());
  const otherBuilder = new InitialReadIndexBuilder({}); otherBuilder.update(owner, undefined, collect(1).finish());
  const otherIndex = finish(otherBuilder.planFinish());
  expect(isReadIndexPage(index.MISSING!)).toBe(true); expect(isReadIndexPage({kind: "read-index-page"})).toBe(false);
  expect(equalData(index.MISSING, otherIndex.MISSING)).toBe(false); expect(equalData(index.MISSING, index.MISSING)).toBe(true);
  expect(detachData(index.MISSING)).toBe(index.MISSING);
  expect([...readIndexPages(index.MISSING)].filter(page => page.leaf).map(page => page.segments).sort()).toEqual([1, 2]);
  expect([...intersectingReads(index.MISSING, {sheet: "MISSING", top: 0, bottom: 0, left: 2 ** 35, right: 2 ** 35})]).toHaveLength(300);
  const previous = readStoredCell(initial.cells, 10, 0); if (!previous.present) throw Error("Missing old trace");
  const editor = createDependencyProjection(initial.cells), updated = collect(2).finish();
  captureDependencies(updated, {...owner, row: 10, col: 0}, previous.value); editor.set(10, 0, updated);
  const next = finish(editor.planFinishProjection()), after = readStoredCell(next.cells, 10, 0); if (!after.present) throw Error("Missing new trace");
  expect(dependencyTraceSegments(after.value)[0].count).toBe(2); expect(segments.has(dependencyTraceSegments(after.value)[0].segment)).toBe(false);
  expect(readStoredCell(initial.cells, 10, 0)).toEqual(previous);
  const held = readStoredCell(next.cells, 11, 0); if (!held.present) throw Error("Missing unchanged trace");
  expect(readStoredCell(next.cells, 11, 0)).toEqual(held);
  expect(readUnobservedStoredCell(next.cells, 11, 0)).toEqual(held);
});
it("stores private descriptors through the dedicated codec while preserving observed logical identity and aliases", () => {
  const range = {sheet: "S", top: 1, bottom: 2, left: 3, right: 4};
  const value = ownData({values: [range], inputs: [range], occupancy: [], tables: [], functions: [], visibility: [], names: []});
  const codec = new DependencyCellCodec(), draft = codec.createDraft(); draft.write(0, value); const payload = draft.finish([0]);
  const observed = payload.read(0); expect(observed).toEqual(value); const decoded = payload.readUnobserved!(0);
  expect(decoded).toEqual(value); expect(decoded).not.toBe(value); expect(decoded.values[0]).toBe(decoded.inputs[0]);
  expect(payload.read(0)).toBe(observed); expect(codec.equals(value, decoded)).toBe(true);
  draft.delete(0);
});

it("decodes selector 255 in one segment with 256 distinct target and owner sheet identities", () => {
  const batch = Array.from({length: 256}, (_, slot) => ({owner: {sheetId: `owner-${slot}`, row: slot, col: Number.MAX_SAFE_INTEGER},
    reads: ownData({values: [{sheet: `TARGET-${slot}`, top: slot, bottom: slot, left: 2 ** 35, right: 2 ** 35}], inputs: [], occupancy: [], functions: [], tables: [], names: [], visibility: []})}));
  const tokens = captureDependencyBatch(batch), segments = batch.map(({reads}) => dependencyTraceSegments(reads)[0]);
  expect(tokens).toHaveLength(256); expect(new Set(segments.map(value => value.segment)).size).toBe(1);
  expect(segments[255]).toMatchObject({count: 256, dictionaries: 512});
  const locators = [...traceLocators(tokens[255])]; expect(locators).toHaveLength(1); expect(locators[0].slot).toBe(255);
  expect(locatorEntry(locators[0])).toEqual({sheet: "TARGET-255", top: 255, bottom: 255, left: 2 ** 35, right: 2 ** 35,
    kind: "values", owner: {sheetId: "owner-255", row: 255, col: Number.MAX_SAFE_INTEGER}});
  expect(readDependencies(tokens[255], false).values).toEqual([{sheet: "TARGET-255", top: 255, bottom: 255, left: 2 ** 35, right: 2 ** 35}]);
});
it("preserves a range alias across read kinds and a segment boundary without merging distinct equal ranges", () => {
  const shared = {sheet: "S", top: 0, bottom: 0, left: 0, right: 0};
  const values = [shared, ...Array.from({length: 255}, (_, index) => ({...shared, top: index + 1, bottom: index + 1})), {...shared}];
  const reads = ownData({values, inputs: [shared], occupancy: [shared], functions: [], tables: [], names: [], visibility: []});
  const token = captureDependencies(reads, owner), decoded = readDependencies(token, false);
  expect(dependencyTraceSegments(reads).map(value => value.count)).toEqual([256, 3]);
  expect(decoded.values).toHaveLength(257); expect(decoded.inputs).toHaveLength(1); expect(decoded.occupancy).toHaveLength(1);
  expect(decoded.values[0]).toBe(decoded.inputs[0]); expect(decoded.values[0]).toBe(decoded.occupancy[0]);
  expect(decoded.values[256]).toEqual(decoded.values[0]); expect(decoded.values[256]).not.toBe(decoded.values[0]);
});

it("reuses complete equal traces and metadata-only range spans for separately allocated logical arrays", () => {
  const before = collect(257).finish(), token = captureDependencies(before, owner);
  const copied = ownData(JSON.parse(JSON.stringify(before)) as typeof before);
  expect(copied.values).not.toBe(before.values); expect(captureDependencies(copied, owner, before)).toBe(token);
  const metadata = ownData({...copied, functions: [{id: "custom", volatile: true}]});
  const changedToken = captureDependencies(metadata, owner, before); expect(changedToken).not.toBe(token);
  const oldSegments = dependencyTraceSegments(before), nextSegments = dependencyTraceSegments(metadata);
  expect(nextSegments).toHaveLength(oldSegments.length);
  for (let index = 0; index < oldSegments.length; index++) expect(nextSegments[index].segment).toBe(oldSegments[index].segment);
});

it("seals mixed fresh live owners with an exact long tail while retaining metadata-only and no-op tokens", () => {
  const previous = collect(1).finish(), previousToken = captureDependencies(previous, owner);
  const equal = ownData(JSON.parse(JSON.stringify(previous)) as typeof previous);
  const metadata = ownData({...equal, functions: [{id: "custom", volatile: true}]});
  const long = collect(257).finish(), short = collect(1).finish();
  const tokens = captureDependencyBatch([
    {reads: equal, owner, previous}, {reads: metadata, owner, previous},
    {reads: long, owner: {...owner, row: 3}}, {reads: short, owner: {...owner, row: 4}},
  ]);
  expect(tokens).toHaveLength(4); expect(tokens[0]).toBe(previousToken); expect(tokens[1]).not.toBe(previousToken);
  expect(dependencyTraceSegments(metadata)[0].segment).toBe(dependencyTraceSegments(previous)[0].segment);
  expect(dependencyTraceSegments(long).map(value => value.count)).toEqual([256, 2]);
  expect(dependencyTraceSegments(short)[0].segment).toBe(dependencyTraceSegments(long)[1].segment);
  expect(dependencyTraceSegments(short)[0].bytes).toBe(110);
  expect(readDependencies(tokens[2], false).values).toHaveLength(257); expect(readDependencies(tokens[3], false).values).toHaveLength(1);
});
