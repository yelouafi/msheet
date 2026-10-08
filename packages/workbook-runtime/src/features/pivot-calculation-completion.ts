import { computePivotTabularLayout, validatePivotDefinition, type PivotComputationOutput } from "@msheet/pivot";
import { numberBackend } from "@msheet/core/numeric";
import { equalData } from "../internal/equal-data";
import { ownData } from "../internal/owned-data";
import { restoreDomainData, storeDomainData } from "../model/domain-data";
import { readDocumentRecord } from "../model/document-record";
import type { CalculationBudget } from "../model/calculation-limits";
import { decodeDocumentPivotDefinition } from "./document-pivot-definition";
import { decodeDocumentPivotEffectiveFields } from "./document-pivot-effective-fields";
import { decodeDocumentPivotResult } from "./document-pivot-result";
import { decodeDocumentPivotSourceMembers } from "./document-pivot-source-members";
import type { preparePivotCalculation } from "./pivot-calculation";

type CapturedCalculation = Parameters<typeof preparePivotCalculation>[0] & {readonly budget: CalculationBudget};

/** Accept data from the host's trusted Pivot computation implementation. This
 * checks ownership, shape and captured-schema consistency, not arithmetic or
 * grouped-record correspondence. Those semantics remain the executor's job;
 * recomputing them here would repeat the offloaded work. Publication and stale
 * base checks remain the coordinator's job. No returned snapshot is accepted. */
export function completePivotCalculation(input: CapturedCalculation, returned: unknown) {
  const {budget, numericBackend = numberBackend} = input;
  const output = readDocumentRecord(storeDomainData(returned, budget), ["definition", "fields", "result", "sourceMembers"]);
  const definition = decodeDocumentPivotDefinition(output.definition, budget, numericBackend);
  const fields = decodeDocumentPivotEffectiveFields(output.fields, budget);
  for (let index = 0; index < input.source.fields.length; index++) {
    budget.charge("maxExpressionSteps", 1);
    if (!equalData(fields[index], input.source.fields[index])) throw new TypeError("Pivot completion changed the captured source schema.");
  }
  const groupingKeys = ["dateGroupings", "numericGroupings", "manualGroupings"] as const;
  for (const key of groupingKeys) {
    if (!equalData(definition[key], input.definition[key])) throw new TypeError("Pivot completion changed the captured grouping rules.");
  }
  if (groupingKeys.every(key => input.definition[key].length === 0)
    && (!equalData(definition, input.definition) || fields.length !== input.source.fields.length)) {
    throw new TypeError("Pivot completion changed the captured definition.");
  }
  const result = decodeDocumentPivotResult(output.result, definition, input.source.records.length, budget);
  const sourceMembers = decodeDocumentPivotSourceMembers(output.sourceMembers, fields.map(field => field.id), input.source.records.length, budget, numericBackend);
  const decoded = restoreDomainData<PivotComputationOutput>({definition, fields, result, sourceMembers});
  validatePivotDefinition(decoded.fields, decoded.definition, numericBackend);
  const layout = computePivotTabularLayout({...decoded, allocation: {reserveCells: count => budget.charge("maxMaterializedCells", count)}});
  return ownData({definition, fields, result, sourceMembers, layout: storeDomainData(layout, budget),
    sourceSnapshot: input.source, definitionSnapshot: input.definition, locale: input.locale});
}
