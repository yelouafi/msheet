import type {NamedRangeScope} from "@msheet/core/types";
import {readDocumentRecord as record} from "../model/document-record";
import type {CalculationBudget} from "../model/calculation-limits";
import {ownData, type Immutable} from "../internal/owned-data";

export function decodeNameReferenceScope(input: unknown, sheets: Readonly<Record<string, unknown>> | undefined,
  budget: CalculationBudget): Immutable<NamedRangeScope> {
  const value = record(input, ["kind", "sheetId"]);
  budget.charge("maxMaterializedCells", 1);
  if (value.kind === "workbook") {record(value, ["kind"]); return ownData({kind: "workbook"});}
  if (value.kind !== "worksheet" || typeof value.sheetId !== "string" || !value.sheetId) throw new TypeError("Invalid name reference scope.");
  budget.charge("maxExpressionSteps", value.sheetId.length);
  if (sheets && !Object.hasOwn(sheets, value.sheetId)) throw new TypeError("Missing name reference scope sheet.");
  return ownData({kind: "worksheet", sheetId: value.sheetId});
}
