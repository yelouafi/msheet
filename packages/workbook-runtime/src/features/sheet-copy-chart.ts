import {chartSeriesRangeReferenceKeys} from "../chart-series-source";
import { remapPivotMemberFieldIds } from "@msheet/pivot";
import { ownData, type Immutable } from "../internal/owned-data";
import type { ChartDataSource, ChartRangeReference, ChartSheetObjectSpec } from "../model/chart";
import type { CalculationBudget } from "../model/calculation-limits";

export function copySheetChart(chart: Immutable<ChartSheetObjectSpec>, mapping: {
  readonly sheets: Readonly<Record<string, string>>; readonly tables: Readonly<Record<string, string>>;
  readonly columns: Readonly<Record<string, string>>; readonly pivots: Readonly<Record<string, string>>;
  /** Effective field mappings keyed by the NEW report ID. */
  readonly reportFields: Readonly<Record<string, Readonly<Record<string, string>>>>;
}, budget: CalculationBudget): Immutable<ChartSheetObjectSpec> {
  const mapped = (kind: "sheets" | "tables" | "pivots", id: string) => Object.hasOwn(mapping[kind], id) ? mapping[kind][id]! : id;
  const range = <T extends Immutable<ChartRangeReference>>(value: T): T => {
    budget.charge("maxMaterializedCells", 1);
    return {...value, sheetId: mapped("sheets", value.sheetId)};
  };
  let source: Immutable<ChartDataSource> | undefined = chart.source;
  if (source?.kind === "range") source = range(source);
  else if (source?.kind === "namedRange" && source.scope?.kind === "worksheet")
    source = {...source, scope: {...source.scope, sheetId: mapped("sheets", source.scope.sheetId)}};
  else if (source?.kind === "table" && Object.hasOwn(mapping.tables, source.tableId)) {
    source = {...source, tableId: mapped("tables", source.tableId), ...(source.columnIds ? {columnIds: source.columnIds.map(id => {
      budget.charge("maxExpressionSteps", 1 + id.length);
      budget.charge("maxMaterializedCells", 1);
      if (!Object.hasOwn(mapping.columns, id)) throw new TypeError("Missing copied chart table column.");
      return mapping.columns[id]!;
    })} : {})};
  } else if (source?.kind === "pivotTableResult") source = {...source, pivotTableId: mapped("pivots", source.pivotTableId)};
  const fields = chart.source?.kind === "pivotTableResult" && Object.hasOwn(mapping.pivots, chart.source.pivotTableId)
    ? mapping.reportFields[mapping.pivots[chart.source.pivotTableId]!] : undefined;
  if (chart.source?.kind === "pivotTableResult" && Object.hasOwn(mapping.pivots, chart.source.pivotTableId) && !fields)
    throw new TypeError("Missing copied PivotChart field map.");
  budget.charge("maxMaterializedCells", 1 + (chart.series?.length ?? 0) + (chart.categoryStyles?.length ?? 0));
  return ownData({...chart, ...(source ? {source} : {}),
    ...(chart.categorySource ? {categorySource: range(chart.categorySource)} : {}),
    ...(chart.categoryStyles ? {categoryStyles: chart.categoryStyles.map(style => style.sourceLine ? {...style, sourceLine: range(style.sourceLine)} : style)} : {}),
    ...(chart.series ? {series: chart.series.map(series => ({...series,
      ...Object.fromEntries(chartSeriesRangeReferenceKeys.flatMap(key => series[key] ? [[key, range(series[key])]] : [])),
      ...(series.nameSource ? {nameSource: {...series.nameSource, sheetId: mapped("sheets", series.nameSource.sheetId)}} : {}),
      ...(fields && series.semanticKey !== undefined ? {semanticKey: copyPivotSeriesKey(series.semanticKey, fields, budget)} : {}),
    }))} : {}),
  });
}

function copyPivotSeriesKey(key: string, fields: Readonly<Record<string, string>>, budget: CalculationBudget): string {
  budget.charge("maxExpressionSteps", key.length);
  // Reserve a conservative bound before parsing either nested JSON array.
  budget.charge("maxMaterializedCells", key.length);
  let parsed: unknown;
  try {parsed = JSON.parse(key);} catch {return key;}
  if (!Array.isArray(parsed) || parsed.length !== 2 || typeof parsed[0] !== "string" || typeof parsed[1] !== "string") return key;
  let path: unknown;
  try {path = JSON.parse(parsed[0]);} catch {return key;}
  if (!Array.isArray(path) || !path.every(id => typeof id === "string")) return key;
  let maximum = 1;
  for (const field of Object.values(fields)) {budget.charge("maxExpressionSteps", 1 + field.length); maximum = Math.max(maximum, field.length);}
  budget.charge("maxExpressionSteps", key.length * (maximum + 2));
  budget.charge("maxMaterializedCells", path.length);
  return JSON.stringify([JSON.stringify(path.map(id => remapPivotMemberFieldIds(id, fields))), parsed[1]]);
}
