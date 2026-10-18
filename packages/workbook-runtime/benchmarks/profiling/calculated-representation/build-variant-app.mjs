import assert from "node:assert/strict";
import {createHash} from "node:crypto";
import {mkdir, readFile, readdir, writeFile} from "node:fs/promises";
import {resolve} from "node:path";
import {build} from "vite";
import {assertTransformCensus, codecPath, root, transformCalculatedSource} from "./transform.mjs";

const [representation, kind = "release"] = process.argv.slice(2);
assert(["packed", "reference"].includes(representation));
assert(["release", "open-bench"].includes(kind));
const app = resolve(root, "apps/msheet"), output = resolve(root, ".tmp/calculated-representation");
const dist = kind === "release" ? resolve(app, "dist") : resolve(root, ".tmp/open-bench-dist");
const transformed = new Map();
const sha = value => createHash("sha256").update(value).digest("hex");
function plugin() {
  return {name: `benchmark-only-${representation}-calculated-cells`, enforce: "pre",
    transform(source, id) {
      const path = id.split("?")[0];
      const result = transformCalculatedSource(source, path, representation);
      if (!result.changed) return;
      if (path !== codecPath) {
        const hash = sha(result.source);
        const hashes = transformed.get(path) ?? new Set();
        hashes.add(hash);
        transformed.set(path, hashes);
      }
      return result.source;
    },
    transformIndexHtml: {order: "pre", handler() {return [{tag: "script", injectTo: "head-prepend",
      children: `window.__calculatedRepresentationBuild = ${JSON.stringify(representation)};`}];}},
  };
}
await build({root: app, configFile: resolve(app, "vite.config.ts"), mode: kind === "release" ? "production" : "open-bench",
  plugins: [plugin()], worker: {plugins: () => [plugin()]},
  build: {outDir: dist, emptyOutDir: true}, logLevel: "warn"});
assertTransformCensus(transformed.keys());
const html = await readFile(resolve(dist, "index.html"), "utf8");
assert(html.includes(`window.__calculatedRepresentationBuild = ${JSON.stringify(representation)}`));
const assets = (await readdir(resolve(dist, "assets"))).filter(name => name.endsWith(".js")).sort();
const hashes = Object.fromEntries(await Promise.all(assets.map(async name => [name,
  sha(await readFile(resolve(dist, "assets", name)))])));
await mkdir(output, {recursive: true});
const manifest = {representation, kind, dist,
  transformed: Object.fromEntries([...transformed].map(([path, hashes]) => [path, [...hashes].sort()])),
  htmlSha256: sha(html), assets: hashes};
await writeFile(resolve(output, `app-${representation}-${kind}.manifest.json`), JSON.stringify(manifest, null, 2) + "\n");
console.log(JSON.stringify({representation, kind, dist, transformed: transformed.size, assets: assets.length,
  htmlSha256: manifest.htmlSha256}));
