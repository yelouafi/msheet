import assert from "node:assert/strict";
import {createHash} from "node:crypto";
import {mkdir, readFile, writeFile} from "node:fs/promises";
import {resolve} from "node:path";
import {assertTransformCensus, codecPath, root, transformCalculatedSource} from "./transform.mjs";

const here = import.meta.dir;
const output = resolve(root, ".tmp/calculated-representation");
const [representation, target, diagnosticFlag = "plain"] = process.argv.slice(2);
assert(["packed", "reference"].includes(representation));
assert(["browser", "node", "capacity"].includes(target));
assert(["plain", "diagnostic"].includes(diagnosticFlag));
const diagnostic = diagnosticFlag === "diagnostic";
await mkdir(output, {recursive: true});

const transformed = new Map();

const built = await Bun.build({
  entrypoints: [resolve(here, target === "browser" ? "browser-workload.ts"
    : target === "capacity" ? "capacity-workload.ts" : "node-workload.ts")],
  target: target === "browser" ? "browser" : "node", outdir: output,
  naming: `${representation}-${target}-${diagnosticFlag}.js`,
  plugins: [{name: "benchmark-only-calculated-payload", setup(build) {
    build.onLoad({filter: /\.ts$/}, async args => {
      let source = await readFile(args.path, "utf8");
      const transformedSource = transformCalculatedSource(source, args.path, representation, diagnostic);
      source = transformedSource.source;
      if (transformedSource.changed && args.path !== codecPath)
        transformed.set(args.path, createHash("sha256").update(source).digest("hex"));
      return {contents: source, loader: "ts"};
    });
  }}],
});
assert(built.success, built.logs.map(log => log.message).join("; "));
assertTransformCensus(transformed.keys(), diagnostic);
const bundle = resolve(output, `${representation}-${target}-${diagnosticFlag}.js`);
const manifest = {baseline: "85c0fabd", representation, target, diagnostic, transformed: Object.fromEntries(transformed),
  bundle, sha256: createHash("sha256").update(await readFile(bundle)).digest("hex")};
await writeFile(bundle + ".manifest.json", JSON.stringify(manifest, null, 2) + "\n");
console.log(JSON.stringify({bundle, sha256: manifest.sha256, transformed: transformed.size}));
