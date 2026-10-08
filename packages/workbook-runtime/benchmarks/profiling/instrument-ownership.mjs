/** Diagnostic source transform only; preserves the registry and its return values. */
export function instrumentOwnershipSource(source, partitioned = false, debugRange) {
  if (!source.includes('const owned = new WeakSet<object>();') || !source.includes('owned.add(')) {
    throw Error('Missing ownership registry instrumentation anchor.');
  }
  if (debugRange && !/^\d+:\d+$/.test(debugRange)) throw Error('Debug registrations must be START:END');
  if (debugRange && partitioned) throw Error('Native table dump supports the original registry only');
  const [debugStart, debugEnd] = debugRange?.split(':').map(Number) ?? [];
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
  ${debugRange ? `const dump = totals.registrationCalls + 1 >= ${debugStart} && totals.registrationCalls + 1 <= ${debugEnd};
  if (dump) __dumpOwnedRegistry('before', totals.registrationCalls + 1, 0);` : ''}
  const started = performance.now();
  const result = owned.add(value);
  const ms = performance.now() - started;
  const registration = ++totals.registrationCalls;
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
