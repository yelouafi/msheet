import type {NumericBackend} from "@msheet/core/numeric";
import {
  computePivotOutput, computePivotTabularLayout,
  type NormalizedPivotDefinition, type ResolvedPivotSource, type PivotSource, type PivotRegionSource,
} from "@msheet/pivot";
import { ownData, type Immutable } from "../internal/owned-data";
import { restoreDomainData, storeDomainData } from "../model/domain-data";
import type { StoredDomain } from "../model/value";
import type { CalculationBudget } from "../model/calculation-limits";

/** Compute one captured dataset and definition. The caller owns source
 * resolution, placement, revisions and publication; no live workbook query or
 * mutation authority enters this calculation. */
export function preparePivotCalculation(input: {
  readonly source: Immutable<StoredDomain<ResolvedPivotSource<PivotSource | PivotRegionSource>>>;
  readonly definition: Immutable<StoredDomain<NormalizedPivotDefinition>>;
  readonly locale: string;
  readonly numericBackend?: NumericBackend;
  readonly budget?: CalculationBudget;
}) {
  const source = restoreDomainData<ResolvedPivotSource<PivotSource | PivotRegionSource>>(input.source);
  const definition = restoreDomainData<NormalizedPivotDefinition>(input.definition);
  const allocation = input.budget ? Object.freeze({reserveCells: (count: number) => input.budget!.charge("maxMaterializedCells", count)}) : undefined;
  const output = computePivotOutput({fields: source.fields, records: source.records, definition, locale: input.locale, numericBackend: input.numericBackend}, {allocation});
  const layout = computePivotTabularLayout({...output, allocation});
  return ownData({...storeDomainData({...output, layout}), sourceSnapshot: input.source, definitionSnapshot: input.definition, locale: input.locale});
}
