import assert from "node:assert/strict";
import {resolve} from "node:path";

const here = import.meta.dir;
export const root = resolve(here, "../../../../..");
export const codecPath = resolve(here, "codec.ts");
export const constructorSites = new Map([
  ["literal-projection.ts", 1],
  ["prepare-document-formula-calculation.ts", 1],
  ["calculation.ts", 2],
  ["initial-calculated-projection.ts", 1],
]);

function replaceExactly(source, before, after, count, path) {
  const found = source.split(before).length - 1;
  assert.equal(found, count, `Unexpected ${path} source shape for ${before}`);
  return source.replaceAll(before, after);
}

function diagnosticBlockHooks(source, path) {
  source = replaceExactly(source, "export function blockValue<Value>", "function blockValueBase<Value>", 1, path);
  source = replaceExactly(source, "export function blockFieldReader<Value>", "function blockFieldReaderBase<Value>", 1, path);
  source = replaceExactly(source, "export function sealCellBlock<Value>", "function sealCellBlockBase<Value>", 1, path);
  return source + `
export function blockValue<Value>(block: Immutable<CellBlock<Value>>, offset: number, remember = true): Immutable<Value> {
  const started = performance.now(), result = blockValueBase(block, offset, remember);
  (globalThis as any).__calculatedRepresentationProbe?.blockValue(block, performance.now() - started);
  return result;
}
export function blockFieldReader<Value>(block: Immutable<CellBlock<Value>>, offset: number): CellFieldReader {
  const reader = blockFieldReaderBase(block, offset), probe = (globalThis as any).__calculatedRepresentationProbe;
  if (!probe?.isCalculated(block)) {probe?.otherFieldReader(); return reader;}
  return Object.assign((path: readonly string[]) => {
    const started = performance.now(), result = reader(path);
    probe.field(block, "read", performance.now() - started);
    return result;
  }, {hasOnly: (path: readonly string[], allowed: readonly string[], exact?: boolean) => {
    const started = performance.now(), result = reader.hasOnly(path, allowed, exact);
    probe.field(block, "hasOnly", performance.now() - started);
    return result;
  }});
}
export function sealCellBlock<Value>(draft: CellBlockDraft<Value>, base?: Immutable<CellBlock<Value>>, codec?: CellBlockCodec<Value>): Immutable<CellBlock<Value>> | null {
  const started = performance.now(), result = sealCellBlockBase(draft, base, codec);
  (globalThis as any).__calculatedRepresentationProbe?.seal(codec, result, performance.now() - started);
  return result;
}
`;
}

/** Shared benchmark-only source switch for Bun workloads and Vite app builds. */
export function transformCalculatedSource(source, path, representation, diagnostic = false) {
  assert(["packed", "reference"].includes(representation));
  path = path.split("?")[0];
  if (path === codecPath) return {source: source
    .replace('"__REPRESENTATION__"', JSON.stringify(representation))
    .replace('"__DIAGNOSTIC__"', JSON.stringify(String(diagnostic))), changed: true};
  if (!path.startsWith(resolve(root, "packages/workbook-runtime/src") + "/"))
    return {source, changed: false};
  const name = path.split("/").at(-1);
  let changed = false;
  if (constructorSites.has(name)) {
    source = replaceExactly(source, "new PackedCellCodec<CalculatedCell>()",
      "createCalculatedCellCodec<CalculatedCell>()", constructorSites.get(name), path);
    source = `import {createCalculatedCellCodec} from ${JSON.stringify(codecPath)};\n` + source;
    changed = true;
  }
  if (name === "cell-store.ts") {
    const before = "let projected = accepted ? projectCellBlock<Value, Next>(block, projection.fields) : undefined;";
    const after = diagnostic
      ? `const projectionStarted = performance.now();
        let projected = accepted && !(codec as any)?.benchmarkReference ? projectCellBlock<Value, Next>(block, projection.fields) : undefined;
        (globalThis as any).__calculatedRepresentationProbe?.project(codec, projected, performance.now() - projectionStarted);`
      : "let projected = accepted && !(codec as any)?.benchmarkReference ? projectCellBlock<Value, Next>(block, projection.fields) : undefined;";
    source = replaceExactly(source, before, after, 1, path);
    changed = true;
  }
  if (name === "cell-store-block.ts" && diagnostic) {
    source = diagnosticBlockHooks(source, path);
    changed = true;
  }
  return {source, changed};
}

export function assertTransformCensus(paths, diagnostic = false) {
  const expected = [...constructorSites.keys(), "cell-store.ts", ...(diagnostic ? ["cell-store-block.ts"] : [])];
  assert.deepEqual([...paths].map(path => path.split("/").at(-1)).sort(), expected.sort(),
    "Calculated representation source-transform sites differ.");
}
