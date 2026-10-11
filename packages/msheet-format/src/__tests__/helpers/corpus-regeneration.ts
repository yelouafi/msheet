import {CALCULATION_SEMANTICS_VERSION} from "@msheet/workbook-runtime";
import {corpusJson, type CorpusProjection} from "./corpus-projection";

export interface CorpusCandidate {
  readonly name: string;
  readonly native: string;
  readonly results: CorpusProjection;
  readonly previousNative?: string;
  readonly previousResults?: string;
}

function changedPaths(before: unknown, after: unknown, path = ""): string[] {
  if (JSON.stringify(before) === JSON.stringify(after)) return [];
  if (before && after && typeof before === "object" && typeof after === "object" && !Array.isArray(before) && !Array.isArray(after)) {
    const left = before as Record<string, unknown>, right = after as Record<string, unknown>;
    return [...new Set([...Object.keys(left), ...Object.keys(right)])].flatMap(key => changedPaths(left[key], right[key], path ? `${path}.${key}` : key));
  }
  return [path];
}

/** Plan the complete corpus before any filesystem writes, including cross-workbook bump coverage. */
export function planCorpusRegeneration(candidates: readonly CorpusCandidate[]) {
  let bumped = false, changed = false;
  const writes: {name: string; native?: string; results?: string}[] = [];
  for (const candidate of candidates) {
    const nextText = corpusJson(candidate.results);
    if (candidate.previousResults !== undefined) {
      const previous = JSON.parse(candidate.previousResults) as CorpusProjection;
      const differences = changedPaths(previous, candidate.results).filter(path => path !== "calculationSemantics");
      if (previous.calculationSemantics === CALCULATION_SEMANTICS_VERSION && differences.length)
        throw new Error(`Corpus ${candidate.name}: results changed under calculation stamp ${CALCULATION_SEMANTICS_VERSION}: ${differences.join(", ")}; bump CALCULATION_SEMANTICS_VERSION. No files written.`);
      bumped ||= previous.calculationSemantics !== CALCULATION_SEMANTICS_VERSION;
      changed ||= differences.length > 0;
    }
    const native = candidate.previousNative === candidate.native ? undefined : candidate.native;
    // Identical same-stamp projections keep the old results bytes, including whitespace.
    const results = candidate.previousResults === undefined || JSON.parse(candidate.previousResults).calculationSemantics !== CALCULATION_SEMANTICS_VERSION ? nextText : undefined;
    if (native !== undefined || results !== undefined) writes.push({name: candidate.name, ...(native === undefined ? {} : {native}), ...(results === undefined ? {} : {results})});
  }
  if (bumped && !changed) throw new Error("Calculation stamp bumped with no changed corpus results: add a corpus cell that exhibits this change. No files written.");
  return writes;
}
