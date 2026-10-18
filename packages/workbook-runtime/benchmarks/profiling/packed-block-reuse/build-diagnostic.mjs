import assert from "node:assert/strict";
import {resolve} from "node:path";

const root = resolve(import.meta.dir, "../../../../..");
const file = resolve(root, "packages/workbook-runtime/src/internal/cell-store-block.ts");
const outputDir = resolve(root, ".tmp/packed-block-reuse");
const replacements = [
  ["const value = blockValue(original, offset);",
    "(globalThis as any).__packedRebuildProbe && (globalThis as any).__packedRebuildProbe.decoded++;\n      const value = blockValue(original, offset);"],
  ["const payload = codec.pack(values);",
    "const probe = (globalThis as any).__packedRebuildProbe;\n    if (probe) for (let offset = 0; offset < 64; offset++) if (hasBlockOffset(draft, offset) && !Object.hasOwn(draft.slots, offset)) probe.recaptured++;\n    const payload = codec.pack(values);"],
  ["else replacement.writeCaptured(offset, codec.extractPackedSlot(source.packedGraph, blockSlot(base, offset)));",
    "else {\n            (globalThis as any).__packedRebuildProbe && (globalThis as any).__packedRebuildProbe.reused++;\n            replacement.writeCaptured(offset, codec.extractPackedSlot(source.packedGraph, blockSlot(base, offset)));\n          }"],
];
const result = await Bun.build({entrypoints: [resolve(import.meta.dir, "diagnostic.ts")], target: "node",
  outdir: outputDir, naming: "diagnostic.js",
  plugins: [{name: "count-rebuild-only", setup(build) {
    build.onLoad({filter: /cell-store-block\.ts$/}, async args => {
      assert.equal(args.path, file);
      let contents = await Bun.file(args.path).text();
      for (const [before, after] of replacements) {
        assert.equal(contents.split(before).length, 2, `Missing unique diagnostic anchor: ${before}`);
        contents = contents.replace(before, after);
      }
      return {contents, loader: "ts"};
    });
  }}]});
if (!result.success) throw Error(result.logs.map(String).join("\n"));
console.log(resolve(outputDir, "diagnostic.js"));
