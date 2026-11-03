#!/usr/bin/env node
// Data-driven probe of real Excel on macOS (AppleScript object model).
// Usage: node scripts/excel-probe.mjs cases.json [--json]
// Procedure, safety rules and the trial-licence limits: docs/excel-probing.md.
//
// cases.json: {"cases": [{"id": "...", "note": "...", "read": ["A1", "B2"],
//   "steps": [{"set": {"A1": "={1;2;3}"}}, {"clear": ["A1"]}, {"move": {"from": "A1", "to": "C1"}},
//   {"copy": {"from": "A1", "to": "E1"}}, {"bold": ["A1"]}, {"numberFormat": {"A1": "0.0?"}}, {"clearFormats": ["A1"]}, {"rebuild": true}]}]}
// Every case runs in its own new, unsaved workbook that is closed with
// `saving no`, including on errors. After each step the listed cells are read
// (`string value` and `formula2`) without forcing a rebuild, so the snapshot
// shows Excel's incremental result; a `{"rebuild": true}` step runs
// `calculate full rebuild` first.
import {execFileSync} from "node:child_process";
import {readFileSync} from "node:fs";

const args = process.argv.slice(2);
const file = args.find(arg => !arg.startsWith("--"));
if (!file) { console.error("usage: node scripts/excel-probe.mjs cases.json [--json]"); process.exit(2); }
const {cases} = JSON.parse(readFileSync(file, "utf8"));

const quote = text => `"${String(text).replace(/\\/g, "\\\\").replace(/"/g, '\\"')}"`;
const ADDRESS = /^[A-Z]{1,3}[1-9][0-9]*(:[A-Z]{1,3}[1-9][0-9]*)?$/;
const address = text => { if (!ADDRESS.test(text)) throw new Error(`bad address ${text}`); return quote(text); };
const osa = script => execFileSync("osascript", ["-e", script], {encoding: "utf8", timeout: 120_000}).replace(/\n$/, "");
const workbooks = () => osa('tell application "Microsoft Excel" to get name of every workbook');

function stepScript(step) {
  if (step.set) return Object.entries(step.set).map(([cell, input]) => `set formula2 of range ${address(cell)} of ws to ${quote(input)}`).join("\n");
  if (step.clear) return step.clear.map(cell => `clear contents range ${address(cell)} of ws`).join("\n");
  if (step.rebuild) return "calculate full rebuild";
  if (step.copy) return `copy range (range ${address(step.copy.from)} of ws)\npaste worksheet ws destination (range ${address(step.copy.to)} of ws)`;
  if (step.bold) return step.bold.map(cell => `set bold of font object of range ${address(cell)} of ws to true`).join("\n");
  if (step.numberFormat) return Object.entries(step.numberFormat).map(([cell, format]) => `set number format of range ${address(cell)} of ws to ${quote(format)}`).join("\n");
  if (step.clearFormats) return step.clearFormats.map(cell => `clear formats range ${address(cell)} of ws`).join("\n");
  if (step.move) return `cut (range ${address(step.move.from)} of ws)\npaste worksheet ws destination (range ${address(step.move.to)} of ws)`;
  throw new Error(`unknown step ${JSON.stringify(step)}`);
}

function caseScript(probe) {
  const read = probe.read.map(cell => `set out to out & ${address(cell)} & (character id 9) & (string value of range ${address(cell)} of ws) & (character id 9) & (formula2 of range ${address(cell)} of ws) & (character id 10)`).join("\n");
  const steps = probe.steps.map((step, index) => `${stepScript(step)}\nset out to out & "#step ${index + 1}" & (character id 10)\n${read}`).join("\n");
  return `tell application "Microsoft Excel"
set wb to make new workbook
try
set ws to active sheet of wb
set calculation to calculation automatic
set out to ""
${steps}
close wb saving no
return out
on error errorMessage number errorNumber
try
close wb saving no
end try
error errorMessage number errorNumber
end try
end tell`;
}

function parse(output) {
  const steps = [];
  for (const line of output.split("\n")) {
    if (line.startsWith("#step ")) steps.push({});
    else if (line) { const [cell, value, formula] = line.split("\t"); steps.at(-1)[cell] = formula ? {value, formula} : {value}; }
  }
  return steps;
}

const before = workbooks();
const version = osa('tell application "Microsoft Excel" to get version as string');
const results = [];
for (const probe of cases) {
  try { results.push({id: probe.id, steps: parse(osa(caseScript(probe)))}); }
  catch (error) { results.push({id: probe.id, error: String(error.stderr || error.message).trim()}); }
}
const after = workbooks();
if (after !== before) console.error(`WARNING: open workbooks changed from [${before}] to [${after}]; close only probe-created ones, after checking they are empty.`);

if (args.includes("--json")) console.log(JSON.stringify({excel: version, date: new Date().toISOString().slice(0, 10), results}, null, 2));
else {
  console.log(`Excel ${version}, ${new Date().toISOString().slice(0, 10)}`);
  for (const result of results) {
    const probe = cases.find(item => item.id === result.id);
    console.log(`\n== ${result.id}${probe.note ? ` — ${probe.note}` : ""}`);
    if (result.error) { console.log(`  ERROR ${result.error}`); continue; }
    result.steps.forEach((cells, index) => {
      const shown = Object.entries(cells).map(([cell, {value}]) => `${cell}=${value === "" ? "∅" : value}`).join("  ");
      console.log(`  ${index + 1}. ${JSON.stringify(probe.steps[index])}\n     ${shown}`);
    });
  }
}
