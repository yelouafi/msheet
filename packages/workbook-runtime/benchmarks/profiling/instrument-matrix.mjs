/** Extend the existing matrix's timers without replacing its workbook/guard logic.
 * Used only in diagnostic browser bundles; production and the matrix stay intact. */
export function instrumentMatrixSequence(source, {ownership = false} = {}) {
  function once(anchor, replacement) {
    if (source.split(anchor).length !== 2) throw Error('Missing/ambiguous matrix sequence anchor: ' + anchor);
    source = source.replace(anchor, replacement);
  }
  once('const results = [];', `const results = [];
const sequenceStartMs = performance.now();
let transactionOrdinal = 0;
const sequenceOptions = globalThis.__matrixOptions;
function registrationCalls() {return ${ownership ? 'globalThis.__ownershipProbe?.registrationCalls ?? 0' : 'null'};}
function startTransaction(label) {
  const registrationBefore = registrationCalls();
  const probe = ${ownership ? '{counts: {}}' : 'undefined'};
  ${ownership ? 'globalThis.__calcProbe = probe;' : ''}
  return {label, ordinal: ++transactionOrdinal, registrationBefore, probe, startMs: performance.now()};
}
function endTransaction(span) {
  const endMs = performance.now();
  ${ownership ? 'globalThis.__calcProbe = undefined;' : ''}
  return {...span, endMs, ms: endMs - span.startMs, registrationAfter: registrationCalls()};
}`);
  once('for (const shape of shapes) {', `for (const shape of shapes) {
  const shapeStartMs = performance.now();
  const shapeRegistrationsBefore = registrationCalls();
  const branchSteps = shape.startsWith('branch') ? sequenceOptions.branchSteps : null;
  const shapeWarmups = branchSteps === null ? warmups : Math.min(warmups, branchSteps);
  const shapeIterations = branchSteps === null ? iterations : branchSteps - shapeWarmups;`);
  once('  try {\n    const writes =', `  const constructedMs = performance.now();
  let shapeResult;
  try {
    const writes =`);
  once('    assert.equal((await runtime.execute({kind: "cells.write", sheetId, writes})).status, "committed");', `    const setupSpan = startTransaction('setup');
    let setupResult, setup;
    try {setupResult = await runtime.execute({kind: "cells.write", sheetId, writes});}
    finally {setup = endTransaction(setupSpan);}
    assert.equal(setupResult.status, "committed");
    const setupEndMs = performance.now();`);
  once('    const samples = [];', '    const samples = [], allSamples = [];');
  once('step <= warmups + iterations', 'step <= shapeWarmups + shapeIterations');
  once('      const start = performance.now();\n      const result = await runtime.execute({kind: "cells.write", sheetId, writes: [{row: editRow, col: 0, input}]});\n      const ms = performance.now() - start;', `      const span = startTransaction(step <= shapeWarmups ? 'warmup' : 'measured');
      let result, transaction;
      try {result = await runtime.execute({kind: "cells.write", sheetId, writes: [{row: editRow, col: 0, input}]});}
      finally {transaction = endTransaction(span);}
      const ms = transaction.ms;`);
  once('      if (step > warmups) samples.push({ms, changedTraces, changedValues, stamped});', `      const guardEndMs = performance.now();
      const sample = {...transaction, step, measuredStep: step > shapeWarmups ? step - shapeWarmups : null,
        guardEndMs, guardMs: guardEndMs - transaction.endMs, changedTraces, changedValues, stamped};
      allSamples.push(sample);
      if (step > shapeWarmups) samples.push(sample);`);
  once('    results.push({shape, count: size, warmups, iterations,', `    shapeResult = {shape, count: size, warmups: shapeWarmups, iterations: shapeIterations,
      shapeStartMs, setupEndMs, constructionMs: constructedMs - shapeStartMs,
      setupInclusiveMs: setupEndMs - shapeStartMs, setup, shapeRegistrationsBefore,
      allSamples,`);
  once('maxMs: times.at(-1), samples});', 'maxMs: times.at(-1), samples};\n    results.push(shapeResult);');
  once('  } finally {runtime.dispose();}', `  } finally {
    const disposeStartMs = performance.now(); runtime.dispose();
    if (shapeResult) {
      shapeResult.shapeEndMs = performance.now();
      shapeResult.elapsedMs = shapeResult.shapeEndMs - shapeStartMs;
      shapeResult.disposeMs = shapeResult.shapeEndMs - disposeStartMs;
      shapeResult.shapeRegistrationsAfter = registrationCalls();
    }
  }`);
  once('console.log(JSON.stringify({runtime:', `const sequenceEndMs = performance.now();
console.log(JSON.stringify({sequence: {startMs: sequenceStartMs, endMs: sequenceEndMs,
  elapsedMs: sequenceEndMs - sequenceStartMs, transactionCount: transactionOrdinal,
  setupInclusiveMs: results.reduce((sum, r) => sum + r.setupInclusiveMs, 0),
  setupExecuteMs: results.reduce((sum, r) => sum + r.setup.ms, 0),
  warmupExecuteMs: results.reduce((sum, r) => sum + r.allSamples.filter(s => s.label === 'warmup').reduce((a, s) => a + s.ms, 0), 0),
  measuredExecuteMs: results.reduce((sum, r) => sum + r.samples.reduce((a, s) => a + s.ms, 0), 0),
  guardMs: results.reduce((sum, r) => sum + r.allSamples.reduce((a, s) => a + s.guardMs, 0), 0)}, runtime:`);
  return source;
}
