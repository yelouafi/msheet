type Kind = "packed" | "reference";

/** Installed only in diagnostic bundles. Timing bundles have no per-cell hooks. */
export function installProbe() {
  const kinds = new WeakMap<object, Kind>();
  const counters: Record<string, number> = Object.create(null);
  const count = (name: string, amount = 1) => {counters[name] = (counters[name] ?? 0) + amount;};
  const probe = {
    count,
    isCalculated(block: object) {return kinds.has(block);},
    seal(codec: {benchmarkKind?: Kind} | undefined, block: object | null, ms: number) {
      if (!codec?.benchmarkKind || !block) {count("otherSealCalls"); return;}
      kinds.set(block, codec.benchmarkKind);
      count(`${codec.benchmarkKind}SealCalls`);
      count(`${codec.benchmarkKind}SealMs`, ms);
    },
    project(codec: {benchmarkKind?: Kind} | undefined, block: object | undefined, ms: number) {
      if (!codec?.benchmarkKind) return;
      count(`${codec.benchmarkKind}ProjectAttempts`);
      count(`${codec.benchmarkKind}ProjectMs`, ms);
      if (block) {
        kinds.set(block, codec.benchmarkKind);
        count(`${codec.benchmarkKind}ProjectBlocks`);
      }
    },
    blockValue(block: object, ms: number) {
      const kind = kinds.get(block);
      if (!kind) {count("otherFullReads"); return;}
      count(`${kind}FullReads`);
      count(`${kind}FullReadMs`, ms);
    },
    field(block: object, method: "read" | "hasOnly", ms: number) {
      const kind = kinds.get(block);
      if (!kind) return;
      count(`${kind}Field${method === "read" ? "Reads" : "Shapes"}`);
      count(`${kind}FieldMs`, ms);
    },
    otherFieldReader() {count("otherFieldReaders");},
    snapshot() {return {...counters};},
    since(before: Record<string, number>) {
      return Object.fromEntries(Object.entries(counters).map(([name, value]) =>
        [name, value - (before[name] ?? 0)]).filter(([, value]) => value !== 0));
    },
  };
  (globalThis as any).__calculatedRepresentationProbe = probe;
  return probe;
}
