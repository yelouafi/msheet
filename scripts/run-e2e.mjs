import {spawn, spawnSync} from "node:child_process";
import {createWriteStream} from "node:fs";
import {mkdir, readFile, readdir, writeFile} from "node:fs/promises";
import {fileURLToPath} from "node:url";
import {join, resolve} from "node:path";
import {readE2eSummary} from "./e2e-summary.mjs";
import {findFocusedTests} from "./e2e-source.mjs";

const root = fileURLToPath(new URL("../", import.meta.url));
const app = join(root, "apps/msheet"), directory = join(app, "tests/webview");
const artifacts = join(root, ".tmp/e2e");
await mkdir(artifacts, {recursive: true});
await writeFile(join(artifacts, "summary.json"), JSON.stringify({complete: false, results: []}, null, 2));

// This gate includes the native macOS pasteboard, WKWebView, Chrome, and PDF.
// Unsupported hosts fail explicitly rather than reporting skipped tests as green.
if (process.platform !== "darwin") throw Error("The full E2E gate requires macOS. See docs/e2e-testing.md.");
const preflight = spawnSync("bun", ["-e", "if (typeof Bun.WebView !== 'function') throw Error('Bun.WebView is required')"], {encoding: "utf8"});
if (preflight.error || preflight.status !== 0) throw Error(`Bun with WebView is required: ${preflight.error ?? preflight.stderr}`);
// Native input/rendering needs an awake display throughout this long gate.
// The assertion ends with this runner, including interrupted runs.
const awake = spawn("/usr/bin/caffeinate", ["-di", "-w", String(process.pid)], {stdio: "ignore"});
awake.unref();
process.on("exit", () => awake.kill());

const files = (await readdir(directory)).filter(file => file.endsWith(".test.ts"));
const groups = [
  ["compiled", files.filter(file => file.startsWith("runtime-release")).sort()],
  ["source", files.filter(file => file.startsWith("smoke-")).sort()],
  ["browser-integration", ["replacement-editor.test.ts", "pivot-worker.test.ts", "native-export-worker.test.ts", "scheduled-calculation.test.ts"]],
  ["system-clipboard", ["system-clipboard.test.ts"]],
];
// Also inspect shared behavior/fixture modules, where tests may be registered.
for (const entry of await readdir(directory, {recursive: true})) {
  if (!/\.tsx?$/.test(entry)) continue;
  const focused = findFocusedTests(await readFile(join(directory, entry), "utf8"), entry);
  if (focused.length) throw Error(`Focused E2E tests are forbidden: ${entry}:${focused.join(",")}`);
}
const results = [];
let failed = false;
for (const [group, suites] of groups) {
  if (!suites.length) throw Error(`No E2E suites found for ${group}.`);
  for (const file of suites) {
    const logPath = join(artifacts, file.replace(/\.test\.ts$/, ".log"));
    const log = createWriteStream(logPath);
    const started = Date.now();
    let output = "";
    console.log(`\nE2E ${group}: ${file}`);
    const child = spawn("bun", ["test", `tests/webview/${file}`], {cwd: app, env: {...process.env,
      ...(group === "system-clipboard" ? {MSHEET_SYSTEM_CLIPBOARD_TESTS: "1", MSHEET_SYSTEM_CLIPBOARD_EXTERNAL: "1"} : {})},
      stdio: ["ignore", "pipe", "pipe"]});
    for (const stream of [child.stdout, child.stderr]) stream.on("data", chunk => {
      output += chunk; log.write(chunk); process.stdout.write(chunk);
    });
    let forcedTermination, timedOut = false;
    const timeout = setTimeout(() => {
      timedOut = true;
      child.kill("SIGTERM");
      forcedTermination = setTimeout(() => child.kill("SIGKILL"), 5000);
    }, 10 * 60_000);
    const code = await new Promise(resolveCode => {
      child.on("error", error => {output += String(error); log.write(String(error));});
      child.on("close", resolveCode);
    });
    clearTimeout(timeout);
    clearTimeout(forcedTermination);
    await new Promise(resolveLog => log.end(resolveLog));
    const summary = readE2eSummary(output, code, timedOut);
    results.push({group, file, ...summary, elapsedMs: Date.now() - started,
      log: resolve(logPath)});
    await writeFile(join(artifacts, "summary.json"), JSON.stringify({complete: false, results}, null, 2));
    if (!summary.ok) {failed = true; break;}
  }
  if (failed) break;
}
await writeFile(join(artifacts, "summary.json"), JSON.stringify({complete: !failed, results}, null, 2));
if (failed) {
  console.error("E2E gate failed or skipped required coverage. Diagnostics: .tmp/e2e/summary.json");
  process.exitCode = 1;
} else {
  console.log(`E2E gate passed ${results.reduce((sum, result) => sum + result.passes, 0)} tests across ${results.length} suites, with no skips.`);
}
