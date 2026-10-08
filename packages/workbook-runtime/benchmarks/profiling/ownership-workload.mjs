import {WorkbookRuntime} from '../../src/WorkbookRuntime.ts';
import {readStoredCell} from '../../src/internal/cell-store.ts';

function check(value, message) {if (!value) throw Error(message);}
const turn = () => new Promise(resolve => setTimeout(resolve, 0));
const registrations = () => globalThis.__ownershipProbe?.registrationCalls ?? null;

/** Timers and active hooks end before guards, history handling or heap sampling. */
export async function captureExecution(execute) {
  const probe = {phases: {}, counts: {}};
  const registrationsBefore = registrations();
  globalThis.__calcProbe = probe;
  const startMs = performance.now();
  let result, endMs;
  try {result = await execute(); endMs = performance.now();}
  finally {globalThis.__calcProbe = undefined;}
  return {result, sample: {startMs, endMs, ms: endMs - startMs,
    registrationsBefore, registrationsAfter: registrations(), ...probe}};
}

export async function runOwnershipWorkload({count = 10_000, steps = 60, cycles = 1,
  historyLimit = 0, heap = () => null, onStage = () => {}} = {}) {
  check(Number.isSafeInteger(count) && count > 0, 'Positive formula count required');
  check(Number.isSafeInteger(steps) && steps > 0 && Number.isSafeInteger(cycles) && cycles > 0, 'Positive steps/cycles required');
  check(historyLimit === 'all' || Number.isSafeInteger(historyLimit) && historyLimit >= 0, 'Invalid retained history limit');
  const samples = [], stages = [], history = [], sheetId = 'sheet-1';
  const record = async (stage, cycle, step) => {
    check(globalThis.__calcProbe === undefined, 'Transaction probe escaped into guards');
    const observation = {stage, cycle, step, atMs: performance.now(),
      registrationCalls: registrations(), historyHandles: history.length, heap: await heap(stage)};
    stages.push(observation); await onStage(observation);
  };
  await record('modules-loaded', 0, 0);
  for (let cycle = 1; cycle <= cycles; cycle++) {
    let runtime = new WorkbookRuntime({rows: count + 10, cols: 3}, error => {throw error;});
    try {
      const seed = async () => {
        const result = await runtime.execute({kind: 'cells.write', sheetId, writes: [
          {row: 0, col: 0, input: '1'},
          ...Array.from({length: count}, (_, i) => ({row: i + 1, col: 0, input: `=A1+${i + 1}`})),
        ]});
        check(result.status === 'committed', 'Fixture setup rejected');
      };
      await seed(); await record('seeded', cycle, 0);
      const edit = async step => {
        const source = step % 2 ? 2 : 1, before = runtime.read().state.calculation;
        const {result, sample} = await captureExecution(() => runtime.execute({kind: 'cells.write', sheetId,
          writes: [{row: 0, col: 0, input: String(source)}]}));
        check(result.status === 'committed', 'Fanout edit rejected');
        const state = runtime.read().state, calculation = state.calculation;
        check(calculation.readIndex === before.readIndex, 'Fanout changed reverse index');
        check(calculation.dependencies[sheetId] === before.dependencies[sheetId], 'Fanout changed dependency root');
        for (let row = 1; row <= count; row++) {
          const cell = readStoredCell(calculation.cells[sheetId], row, 0);
          check(cell.present && cell.value.value?.kind === 'number' && cell.value.value.value === row + source, 'Wrong fanout result at ' + row);
          const stamp = readStoredCell(calculation.formulaEvaluations[sheetId], row, 0);
          check(stamp.present && stamp.value === state.evaluation, 'Wrong replay stamp at ' + row);
        }
        check(globalThis.__calcProbe === undefined, 'Guards ran with an active transaction probe');
        check(sample.registrationsAfter === registrations(), 'Guards unexpectedly registered owned data');
        if (historyLimit !== 0) {
          history.push(result.commit.history);
          if (historyLimit !== 'all' && history.length > historyLimit) history.shift();
        }
        // Only numbers/plain diagnostic records leave this scope; no snapshots.
        samples.push({cycle, step, ...sample, historyHandles: history.length});
      };
      for (let step = 1; step <= steps; step++) {
        await edit(step);
        if (step % 10 === 0 || step === steps) {await turn(); await record('edits', cycle, step);}
      }
      await record('history-retained', cycle, steps);
      history.length = 0;
      await turn(); await record('history-released', cycle, steps);
    } finally {history.length = 0; runtime.dispose(); runtime = undefined;}
    // No forced collection; natural collection and allocator reservations remain visible.
    for (let job = 0; job < 4; job++) await turn();
    await record('disposed', cycle, steps);
  }
  const times = samples.map(s => s.ms).sort((a, b) => a - b);
  const quantile = p => times[Math.max(0, Math.ceil(p * times.length) - 1)];
  return {count, steps, cycles, historyLimit, samples, stages,
    summary: {medianMs: (times[Math.floor(times.length / 2)] + times[Math.floor((times.length - 1) / 2)]) / 2,
      p95Ms: quantile(.95), maxMs: times.at(-1)}, ownershipTotals: globalThis.__ownershipProbe,
    scope: 'Fixed fanout WorkbookRuntime.execute, all values/stamps/index identities checked outside timing. Registration calls are cumulative activity, not unique/live objects. No forced GC during timed edits; optional endpoint collection is declared by the runner.'};
}
