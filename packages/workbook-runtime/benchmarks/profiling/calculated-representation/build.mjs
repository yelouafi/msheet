import assert from "node:assert/strict";
import {createHash} from "node:crypto";
import {mkdir, readFile, writeFile} from "node:fs/promises";
import {resolve} from "node:path";

const here = import.meta.dir;
const root = resolve(here, "../../../../..");
const output = resolve(root, ".tmp/calculated-representation");
const [representation, target, diagnosticFlag = "plain"] = process.argv.slice(2);
assert(["packed", "reference"].includes(representation));
assert(["browser", "node"].includes(target));
assert(["plain", "diagnostic"].includes(diagnosticFlag));
const diagnostic = diagnosticFlag === "diagnostic";
await mkdir(output, {recursive: true});

const constructorSites = new Map([
  ["literal-projection.ts", 1],
  ["prepare-document-formula-calculation.ts", 1],
  ["calculation.ts", 2],
  ["initial-calculated-projection.ts", 1],
]);
const transformed = new Map();
const codecPath = resolve(here, "codec.ts");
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

const built = await Bun.build({
  entrypoints: [resolve(here, target === "browser" ? "browser-workload.ts" : "node-workload.ts")],
  target, outdir: output, naming: `${representation}-${target}-${diagnosticFlag}.js`,
  plugins: [{name: "benchmark-only-calculated-payload", setup(build) {
    build.onLoad({filter: /\.ts$/}, async args => {
      let source = await readFile(args.path, "utf8");
      if (args.path === codecPath) source = source
        .replace('"__REPRESENTATION__"', JSON.stringify(representation))
        .replace('"__DIAGNOSTIC__"', JSON.stringify(String(diagnostic)));
      else if (args.path.startsWith(resolve(root, "packages/workbook-runtime/src") + "/")) {
        const name = args.path.split("/").at(-1);
        if (constructorSites.has(name)) {
          source = replaceExactly(source, "new PackedCellCodec<CalculatedCell>()",
            "createCalculatedCellCodec<CalculatedCell>()", constructorSites.get(name), args.path);
          source = `import {createCalculatedCellCodec} from ${JSON.stringify(codecPath)};\n` + source;
          transformed.set(args.path, createHash("sha256").update(source).digest("hex"));
        }
        if (name === "cell-store.ts") {
          const before = "let projected = accepted ? projectCellBlock<Value, Next>(block, projection.fields) : undefined;";
          const after = diagnostic
            ? `const projectionStarted = performance.now();
        let projected = accepted && !(codec as any)?.benchmarkReference ? projectCellBlock<Value, Next>(block, projection.fields) : undefined;
        (globalThis as any).__calculatedRepresentationProbe?.project(codec, projected, performance.now() - projectionStarted);`
            : "let projected = accepted && !(codec as any)?.benchmarkReference ? projectCellBlock<Value, Next>(block, projection.fields) : undefined;";
          source = replaceExactly(source, before, after, 1, args.path);
          transformed.set(args.path, createHash("sha256").update(source).digest("hex"));
        }
        if (name === "cell-store-block.ts" && diagnostic) {
          source = diagnosticBlockHooks(source, args.path);
          transformed.set(args.path, createHash("sha256").update(source).digest("hex"));
        }
      }
      return {contents: source, loader: "ts"};
    });
  }}],
});
assert(built.success, built.logs.map(log => log.message).join("; "));
assert.equal(transformed.size, diagnostic ? 6 : 5);
const bundle = resolve(output, `${representation}-${target}-${diagnosticFlag}.js`);
const manifest = {baseline: "85c0fabd", representation, target, diagnostic, transformed: Object.fromEntries(transformed),
  bundle, sha256: createHash("sha256").update(await readFile(bundle)).digest("hex")};
await writeFile(bundle + ".manifest.json", JSON.stringify(manifest, null, 2) + "\n");
console.log(JSON.stringify({bundle, sha256: manifest.sha256, transformed: transformed.size}));
