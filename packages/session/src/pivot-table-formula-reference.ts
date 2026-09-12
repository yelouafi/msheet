import { colToLetter } from "@msheet/core/cell-address";
import { isNumericValue } from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";
import {
  localizeFormulaInput,
  serializeSheetName,
} from "@msheet/formula-language";
import type {
  PivotDataQuery,
} from "@msheet/pivot";
import type {
  PivotMemberReference,
} from "@msheet/core/pivot-definition";
import type {
  SpreadsheetEngine,
} from "@msheet/workbook";

function quoteFormulaText(value: string): string {
  return `"${value.replace(/"/g, '""')}"`;
}

function serializePivotItem(
  value: CellValue,
  engine: SpreadsheetEngine,
): string | null {
  if (value === null) return null;
  if (isNumericValue(value)) {
    return engine.getNumericBackend().toCanonicalString(value);
  }
  if (typeof value === "string") return quoteFormulaText(value);
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  return null;
}

function getAbsolutePivotAnchorReference(
  engine: SpreadsheetEngine,
  refSheetId: string,
  editingSheetId: string | null,
  row: number,
  col: number,
): string {
  const label = `$${colToLetter(col)}$${row + 1}`;
  if (!editingSheetId || editingSheetId === refSheetId) return label;

  const sheet = engine.getSheet(refSheetId);
  return sheet ? `${serializeSheetName(sheet.name)}!${label}` : label;
}

function createPivotQueryItems(
  members: readonly PivotMemberReference[],
  fieldNameById: ReadonlyMap<string, string>,
): PivotDataQuery["items"] | null {
  const items: NonNullable<PivotDataQuery["items"]>[number][] = [];
  for (const member of members) {
    const field = fieldNameById.get(member.fieldId);
    if (!field || member.displayValue === null) return null;
    if (
      typeof member.displayValue === "object"
      && !isNumericValue(member.displayValue)
    ) {
      return null;
    }
    items.push({ field, item: member.displayValue });
  }
  return items;
}

/**
 * Builds the semantic formula expression used when a formula points at a
 * generated PivotTable value. Returns null when the clicked cell cannot be
 * represented by an unambiguous GETPIVOTDATA query, allowing the editor to
 * fall back to its normal cell-reference behavior.
 */
export function buildPivotTableFormulaReferenceLabel(
  engine: SpreadsheetEngine,
  refSheetId: string,
  row: number,
  col: number,
  editingSheetId: string | null,
): string | null {
  if (!engine.getFormulaFunctionRegistry().getFunctionDefinition("getpivotdata")) {
    return null;
  }

  const match = engine.getPivotGeneratedCell(refSheetId, row, col);
  const coordinates = match?.cell.coordinates;
  if (!match || !coordinates) return null;

  const state = engine.getPivotTableResultState(match.pivotTableId);
  const measure = state?.result?.measures.find(
    (candidate) => candidate.id === coordinates.measureId,
  );
  if (!state?.sourceFields || !measure) return null;

  const fieldNameById = new Map(
    state.sourceFields.map((field) => [field.id, field.name]),
  );
  const members = [...coordinates.row, ...coordinates.column];
  const items = createPivotQueryItems(members, fieldNameById);
  if (!items) return null;

  const query: PivotDataQuery = {
    dataField: measure.caption,
    ...(items.length > 0 ? { items } : {}),
  };
  if (!engine.getPivotTableData(match.pivotTableId, query).ok) return null;

  const serializedItems: string[] = [];
  for (const item of items) {
    const serializedItem = serializePivotItem(item.item, engine);
    if (!serializedItem) return null;
    serializedItems.push(quoteFormulaText(item.field), serializedItem);
  }

  const anchor = getAbsolutePivotAnchorReference(
    engine,
    refSheetId,
    editingSheetId,
    match.region.anchor.row,
    match.region.anchor.col,
  );
  const canonicalFormula = `=GETPIVOTDATA(${[
    quoteFormulaText(measure.caption),
    anchor,
    ...serializedItems,
  ].join(",")})`;
  const settings = engine.getSettings();
  const localizedFormula = localizeFormulaInput(canonicalFormula, {
    locale: engine.getLocale() ?? settings.locale,
    functionLanguage: settings.functionLanguage,
    decimalSeparator: settings.decimalSeparator,
    functionRegistry: engine.getFormulaFunctionRegistry(),
  });
  return localizedFormula.slice(1);
}
