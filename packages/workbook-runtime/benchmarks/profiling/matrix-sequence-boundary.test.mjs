import {test} from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import {fileURLToPath, pathToFileURL} from 'node:url';
import {spawnSync} from 'node:child_process';
import {instrumentMatrixSequence} from './instrument-matrix.mjs';

const root = fileURLToPath(new URL('../../../../', import.meta.url));
function runFixture(failure, branchSteps) {
  const dir = fs.mkdtempSync(path.join(root, '.tmp', 'matrix-boundary-'));
  try {
    let source = instrumentMatrixSequence(fs.readFileSync(new URL('../formula-recalc-matrix.ts', import.meta.url), 'utf8'), {ownership: true});
    source = source.replace('from "../src/WorkbookRuntime"', 'from "msheet-source:packages/workbook-runtime/src/WorkbookRuntime.ts"')
      .replace('from "../src/internal/cell-store"', 'from "msheet-source:packages/workbook-runtime/src/internal/cell-store.ts"')
      .replace('Number(process.env.FORMULA_COUNT ?? 10_000)', '20')
      .replace('Number(process.env.FORMULA_WARMUPS ?? 5)', '2')
      .replace('Number(process.env.FORMULA_ITERATIONS ?? 20)', '3')
      .replace(/const shapes = .* as const;/, 'const shapes = ["chain-equivalent", "branch-switch", "range-disjoint"] as const;')
      .replace('    assert.equal(setupResult.status, "committed");', '    globalThis.__guardOwned(); assert.equal(setupResult.status, "committed");')
      .replace('      assert.equal(result.status, "committed");', '      globalThis.__guardOwned(); assert.equal(result.status, "committed");')
      .replace('try {setupResult = await runtime.execute', `try {if (${failure === 'setup'}) throw Error('fixture failure'); setupResult = await runtime.execute`)
      .replace('try {result = await runtime.execute', `try {if (${failure === 'edit'}) throw Error('fixture failure'); result = await runtime.execute`)
      .replace('console.log(JSON.stringify(', 'globalThis.__fixtureResult = ').replace('}, null, 2));', '};');
    const fixture = path.join(dir, 'fixture.ts');fs.writeFileSync(fixture, source);
    const launcher = `import {ownData} from 'msheet-source:packages/core/src/owned-data.ts';
      globalThis.__matrixOptions={branchSteps:${branchSteps}};
      let guards=0;
      globalThis.__guardOwned=()=>{
        if (globalThis.__calcProbe !== undefined) throw Error('guard contaminated transaction');
        ownData({guard:++guards});
      };
      let rejected=false;
      try {await import(${JSON.stringify(pathToFileURL(fixture).href)});}
      catch(error) {if(error.message!=='fixture failure') throw error; rejected=true;}
      console.log(JSON.stringify({rejected,active:globalThis.__calcProbe!==undefined,guards,result:globalThis.__fixtureResult}));`;
    const child = spawnSync(process.execPath, ['--import', fileURLToPath(new URL('./resolve-msheet.mjs', import.meta.url)), '--input-type=module', '--eval', launcher],
      {encoding: 'utf8', env: {...process.env, MSHEET_SOURCE_ROOT: root.replace(/\/$/, ''), PROBE_OWNERSHIP: '1', PROBE_INSTRUMENT: '0'}});
    assert.equal(child.status, 0, child.stderr);
    return JSON.parse(child.stdout);
  } finally {fs.rmSync(dir, {recursive: true, force: true});}
}

test('real matrix guards stay outside sequence probes, including setup and zero branch edits', () => {
  for (const [steps, transactions] of [[0, 13], [2, 15]]) {
    const run = runFixture(null, steps);
    assert.equal(run.rejected, false); assert.equal(run.active, false);
    assert.equal(run.guards, transactions); assert.equal(run.result.sequence.transactionCount, transactions);
    const branch = run.result.results[1];assert.equal(branch.allSamples.length, steps);
    for (const result of run.result.results) {
      for (const span of [result.setup, ...result.allSamples])
        assert.equal(span.probe.counts.ownershipAddCalls, span.registrationAfter - span.registrationBefore);
      for (const [i, span] of result.allSamples.entries()) {
        const previous = i ? result.allSamples[i - 1] : result.setup;
        assert.equal(span.registrationBefore, previous.registrationAfter + 1); // Deliberate guard allocation.
      }
    }
  }
});

test('setup and edit failures clear the actual matrix probe', () => {
  for (const failure of ['setup', 'edit']) {
    const run = runFixture(failure, 2);
    assert.equal(run.rejected, true); assert.equal(run.active, false);
  }
});
