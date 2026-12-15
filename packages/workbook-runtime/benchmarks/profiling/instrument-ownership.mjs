/** Diagnostic source transform only; preserves the registry and its return values. */
export function instrumentOwnershipSource(source, partitioned = false, debugRange, callers = false) {
  if (!source.includes('const owned = new WeakSet<object>();') || !source.includes('owned.add(')) {
    throw Error('Missing ownership registry instrumentation anchor.');
  }
  if (debugRange && !/^\d+:\d+(,\d+:\d+)*$/.test(debugRange)) throw Error('Debug registrations must be START:END[,START:END]');
  if (debugRange && partitioned) throw Error('Native table dump supports the original registry only');
  const debugCondition = debugRange?.split(',').map(range => {
    const [start, end] = range.split(':').map(Number);
    return `(totals.registrationCalls + 1 >= ${start} && totals.registrationCalls + 1 <= ${end})`;
  }).join(' || ');
  // Experimental private membership proof, selected only in diagnostic builds.
  // Classification uses immutable own-key presence, never getters or frozen status.
  if (partitioned) source = source.replace('const owned = new WeakSet<object>();', `
const ownedArrays = new WeakSet<object>(), ownedKinds = new WeakSet<object>(), ownedRecords = new WeakSet<object>();
function ownershipRegistry(value: object): WeakSet<object> {
  return Array.isArray(value) ? ownedArrays : Object.hasOwn(value, 'kind') ? ownedKinds : ownedRecords;
}
const owned = {
  has(value: object) {return ownershipRegistry(value).has(value);},
  add(value: object) {ownershipRegistry(value).add(value); return this;},
};`);
  source = source.replaceAll('owned.add(', '__trackedOwnedAdd(');
  return source + `
function __trackedOwnedAdd(value: object) {
  const totals = globalThis.__ownershipProbe ??= {registrationCalls: 0, stalls: []};
  const probe = globalThis.__calcProbe;
  ${debugRange ? `const dump = ${debugCondition};
  if (dump) __dumpOwnedRegistry('before', totals.registrationCalls + 1, 0);` : ''}
  const started = performance.now();
  const result = owned.add(value);
  const ms = performance.now() - started;
  const registration = ++totals.registrationCalls;
  ${callers ? `// Expensive diagnostic mode: never use these transactions as latency evidence.
  // Store strings/counts only, so attribution cannot retain registered objects.
  const caller = new Error().stack?.split('\\n').slice(1).filter(line => !line.includes('__trackedOwnedAdd') && !line.includes('/core/src/owned-data.ts')).slice(0, 5).join('\\n') ?? 'unknown';
  const shape = Array.isArray(value) ? 'array:' + value.length : Object.keys(value).join(',');
  const key = shape + '\\n' + caller;
  const counts = totals.callers ??= Object.create(null);
  counts[key] = (counts[key] ?? 0) + 1;
  if (probe) {
    const transactionCounts = probe.ownershipCallers ??= Object.create(null);
    transactionCounts[key] = (transactionCounts[key] ?? 0) + 1;
  }` : ''}
  ${debugRange ? "if (dump) __dumpOwnedRegistry('after', registration, ms);" : ''}
  if (probe) probe.counts.ownershipAddCalls = (probe.counts.ownershipAddCalls ?? 0) + 1;
  if (ms >= 1) {
    const stall = {startMs: started, ms, registration, transaction: !!probe,
      arrayLength: Array.isArray(value) ? value.length : undefined};
    totals.stalls.push(stall);
    if (probe) (probe.ownershipStalls ??= []).push(stall);
  }
  return result;
}
${debugRange ? `function __dumpOwnedRegistry(phase: string, registration: number, ms: number) {
  console.error('Ownership native table', phase, registration, ms);
  eval('%DebugPrint(owned)');
}` : ''}
`;
}
