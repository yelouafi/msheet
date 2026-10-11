import {corpusJson, semanticCorpusProjection, type CorpusProjection} from "./corpus-projection";

export interface CorpusCandidate {
  readonly name: string;
  readonly native: string;
  readonly results: CorpusProjection | Parameters<typeof semanticCorpusProjection>[0];
  readonly previousNative?: string;
  readonly previousResults?: string;
}

function canonical(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(canonical);
  if (value && typeof value === "object") return Object.fromEntries(Object.entries(value).sort(([a], [b]) => a.localeCompare(b)).map(([key, entry]) => [key, canonical(entry)]));
  return value;
}
function changedPaths(before: unknown, after: unknown, path = ""): string[] {
  if (JSON.stringify(canonical(before)) === JSON.stringify(canonical(after))) return [];
  if (before && after && typeof before === "object" && typeof after === "object" && !Array.isArray(before) && !Array.isArray(after)) {
    const left = before as Record<string, unknown>, right = after as Record<string, unknown>;
    return [...new Set([...Object.keys(left), ...Object.keys(right)])].flatMap(key => changedPaths(left[key], right[key], path ? `${path}.${key}` : key));
  }
  return [path];
}

// Only new addresses (and visibility for wholly new rows) extend an existing oracle.
function withAdditions(previous: CorpusProjection, next: CorpusProjection): CorpusProjection {
  return {...previous, sheets: Object.fromEntries(Object.entries(previous.sheets).map(([id, sheet]) => {
    const added = Object.entries(next.sheets[id]?.cells ?? {}).filter(([address]) => !(address in sheet.cells));
    const rowOf = (address: string) => Number(address.match(/[1-9]\d*$/)![0]) - 1;
    const oldRows = new Set(Object.keys(sheet.cells).map(rowOf));
    const newRows = new Set(added.map(([address]) => rowOf(address)).filter(row => !oldRows.has(row)));
    const filtered = Object.entries(next.sheets[id]?.filteredRows ?? {}).filter(([row]) => !(row in sheet.filteredRows) && newRows.has(Number(row)));
    return [id, {...sheet, cells: {...sheet.cells, ...Object.fromEntries(added)}, filteredRows: {...sheet.filteredRows, ...Object.fromEntries(filtered)}}];
  }))};
}

/** Plan the complete corpus before any filesystem writes, including cross-workbook bump coverage. */
export function planCorpusRegeneration(candidates: readonly CorpusCandidate[]) {
  for (const candidate of candidates) {
    if ((candidate.previousNative === undefined) !== (candidate.previousResults === undefined))
      throw new Error(`Corpus ${candidate.name}: incomplete fixture pair (native/results). No files written.`);
  }
  let bumped = false, changed = false;
  const writes: {name: string; native?: string; results?: string}[] = [];
  for (const candidate of candidates) {
    // Historical fixtures can still carry presentation metadata on either side.
    const next = semanticCorpusProjection(candidate.results as Parameters<typeof semanticCorpusProjection>[0]);
    const nextText = corpusJson(next);
    let writeResults = candidate.previousResults === undefined;
    if (candidate.previousResults !== undefined) {
      const rawPrevious = JSON.parse(candidate.previousResults) as Parameters<typeof semanticCorpusProjection>[0];
      const previous = semanticCorpusProjection(rawPrevious);
      const differences = changedPaths(previous, next).filter(path => path !== "calculationSemantics");
      const forbidden = changedPaths(withAdditions(previous, next), next).filter(path => path !== "calculationSemantics");
      const stampChanged = previous.calculationSemantics !== next.calculationSemantics;
      if (!stampChanged && forbidden.length)
        throw new Error(`Corpus ${candidate.name}: results changed under calculation stamp ${next.calculationSemantics}: ${forbidden.join(", ")}; bump CALCULATION_SEMANTICS_VERSION. No files written.`);
      bumped ||= stampChanged;
      changed ||= differences.length > 0;
      writeResults = stampChanged || differences.length > 0 || changedPaths(rawPrevious, previous).length > 0;
    }
    const native = candidate.previousNative === candidate.native ? undefined : candidate.native;
    // Equal semantic projections preserve bytes unless removing obsolete presentation fields.
    const results = writeResults ? nextText : undefined;
    if (native !== undefined || results !== undefined) writes.push({name: candidate.name, ...(native === undefined ? {} : {native}), ...(results === undefined ? {} : {results})});
  }
  if (bumped && !changed) throw new Error("Calculation stamp bumped with no changed corpus results: add a corpus cell that exhibits this change. No files written.");
  return writes;
}
