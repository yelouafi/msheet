import assert from "node:assert/strict";
import {createHash} from "node:crypto";
import {resolve} from "node:path";

const [bundle, scenario] = process.argv.slice(2);
assert(bundle && ["distinct", "overlap", "repeated"].includes(scenario));
const filename = resolve(bundle);
const server = Bun.serve({hostname: "127.0.0.1", port: 0, fetch(request) {
  const path = new URL(request.url).pathname;
  if (path === "/") return new Response('<script type="module" src="/bundle.js"></script>',
    {headers: {"content-type": "text/html"}});
  if (path === "/bundle.js") return new Response(Bun.file(filename),
    {headers: {"content-type": "text/javascript"}});
  return new Response("missing", {status: 404});
}});
try {
  await using view = new Bun.WebView({width: 800, height: 600, dataStore: "ephemeral"});
  await view.navigate(`http://127.0.0.1:${server.port}/`);
  let ready = false;
  for (let attempt = 0; attempt < 200; attempt++) {
    ready = String(await view.evaluate("typeof window.calculatedRepresentationBenchmark")) === "object";
    if (ready) break;
    await Bun.sleep(50);
  }
  assert(ready, "Benchmark bundle was not ready.");
  const evaluate = async expression => JSON.parse(String(await view.evaluate(`JSON.stringify(${expression})`)));
  const mode = await view.evaluate("window.calculatedRepresentationBenchmark.mode");
  const diagnostic = String(await view.evaluate("window.calculatedRepresentationBenchmark.diagnostic")) === "true";
  const stages = {};
  const memory = {};
  for (const [name, expression] of [
    ["init", `window.calculatedRepresentationBenchmark.init(${JSON.stringify(scenario)})`],
    ["first", "window.calculatedRepresentationBenchmark.first()"],
    ["single", "window.calculatedRepresentationBenchmark.single()"],
    ["clustered", "window.calculatedRepresentationBenchmark.clustered()"],
    ["dispersed", "window.calculatedRepresentationBenchmark.dispersed()"],
    ["full", "window.calculatedRepresentationBenchmark.full()"],
    ["finish", "window.calculatedRepresentationBenchmark.finish()"],
  ]) {
    stages[name] = await evaluate(`await ${expression}`);
    memory[name] = process.memoryUsage();
  }
  const census = Object.fromEntries(Object.entries(stages).map(([name, stage]) => [name, stage.census]));
  const counters = Object.fromEntries(Object.entries(stages).map(([name, stage]) => [name, stage.counters]));
  const commandCounters = Object.fromEntries(Object.entries(stages).map(([name, stage]) => [name, stage.commandCounters]));
  if (diagnostic) {
    const final = counters.full;
    assert(final, "Missing diagnostic counters.");
    assert((final[`${mode}SealCalls`] ?? 0) > 0, "Selected codec did not rebuild calculated blocks.");
    assert(((final[`${mode}FullReads`] ?? 0) + (final[`${mode}FieldReads`] ?? 0)) > 0,
      "Selected calculated read path was not exercised.");
    if (mode === "packed") assert((final.packedProjectBlocks ?? 0) > 0, "Packed literal projection was not exercised.");
    else assert.equal(final.referenceProjectBlocks ?? 0, 0, "Reference variant kept a packed projection.");
  }
  const semantics = Object.fromEntries(Object.entries(stages).map(([name, stage]) =>
    [name, Object.fromEntries(Object.entries(stage).filter(([key]) =>
      !["ms", "dataMs", "reloadMs", "census", "counters", "commandCounters"].includes(key)))]));
  const sha256 = createHash("sha256").update(JSON.stringify(semantics)).digest("hex");
  console.log(JSON.stringify({mode, diagnostic, scenario,
    ms: Object.fromEntries(Object.entries(stages).map(([name, stage]) => [name, stage.ms ?? stage.dataMs ?? stage.reloadMs])),
    sha256, census, counters: diagnostic ? counters : undefined,
    commandCounters: diagnostic ? commandCounters : undefined, memory}));
} finally {server.stop(true);}
