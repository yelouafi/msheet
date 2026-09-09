import {CURRENT_WORKBOOK_NAME_QUALIFIER, isValidNamedRangeName, normalizeNamedRangeKey} from "@msheet/core/named-ranges";
import {renameNamedRangeRefsInFormula, serializeDefinedName, serializeDefinedNameQualifier, type FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import {ownData, type Immutable} from "../internal/owned-data";
import type {CalculationBudget} from "../model/calculation-limits";
import {readDocumentRecord as record} from "../model/document-record";
import type {NameReferenceRename} from "../model/name-reference-rename";

/** The same decoder guards authored transforms and persisted history. */
export function decodeNameReferenceRename(input: unknown, budget: CalculationBudget): Immutable<NameReferenceRename> {
  const value = record(input, ["kind", "oldName", "newName", "scope", "workbookName", "sheets", "destination"]);
  if (value.kind !== "renameName" || typeof value.oldName !== "string" || typeof value.newName !== "string"
    || !isValidNamedRangeName(value.oldName) || !isValidNamedRangeName(value.newName)) throw new TypeError("Invalid defined-name rename.");
  if (value.workbookName !== null && (typeof value.workbookName !== "string" || !value.workbookName.trim()))
    throw new TypeError("Invalid defined-name workbook qualifier.");
  budget.charge("maxExpressionSteps", value.oldName.length + value.newName.length + (value.workbookName?.length ?? 0));
  const scope = record(value.scope, ["kind", "sheetId"]);
  if (scope.kind !== "workbook" && scope.kind !== "worksheet"
    || scope.kind === "workbook" && scope.sheetId !== undefined
    || scope.kind === "worksheet" && (typeof scope.sheetId !== "string" || !scope.sheetId.trim()))
    throw new TypeError("Invalid defined-name rename scope.");
  if (!Array.isArray(value.sheets) || value.sheets.length === 0 || Object.getPrototypeOf(value.sheets) !== Array.prototype)
    throw new TypeError("Invalid defined-name rename namespace.");
  budget.charge("maxMaterializedCells", value.sheets.length);
  const ids = new Set<string>(), names = new Set<string>();
  const sheets: NameReferenceRename["sheets"][number][] = [];
  for (let index = 0; index < value.sheets.length; index++) {
    const descriptor = Object.getOwnPropertyDescriptor(value.sheets, String(index));
    if (!descriptor || !("value" in descriptor)) throw new TypeError("Invalid defined-name rename worksheet.");
    const sheet = record(descriptor.value, ["id", "name", "hasLocalName"]);
    if (typeof sheet.id !== "string" || !sheet.id.trim() || typeof sheet.name !== "string" || !sheet.name.trim()
      || typeof sheet.hasLocalName !== "boolean" || ids.has(sheet.id) || names.has(normalizeNamedRangeKey(sheet.name)))
      throw new TypeError("Invalid defined-name rename worksheet.");
    budget.charge("maxExpressionSteps", sheet.id.length + sheet.name.length);
    ids.add(sheet.id); names.add(normalizeNamedRangeKey(sheet.name));
    sheets.push({id: sheet.id, name: sheet.name, hasLocalName: sheet.hasLocalName});
  }
  if (scope.kind === "worksheet" && !sheets.some(sheet => sheet.id === scope.sheetId && sheet.hasLocalName))
    throw new TypeError("Missing renamed local name.");
  if (value.workbookName !== null && names.has(normalizeNamedRangeKey(value.workbookName)))
    throw new TypeError("Ambiguous defined-name workbook qualifier.");
  let destination: NameReferenceRename["destination"];
  if (value.destination !== undefined) {
    const entry = record(value.destination, ["hasWorkbookName", "localSheetIds"]);
    if (typeof entry.hasWorkbookName !== "boolean" || !Array.isArray(entry.localSheetIds)
      || Object.getPrototypeOf(entry.localSheetIds) !== Array.prototype) throw new TypeError("Invalid renamed-name destination namespace.");
    const localSheetIds: string[] = [], seen = new Set<string>();
    budget.charge("maxMaterializedCells", entry.localSheetIds.length);
    for (let index = 0; index < entry.localSheetIds.length; index++) {
      const descriptor = Object.getOwnPropertyDescriptor(entry.localSheetIds, String(index));
      if (!descriptor || !("value" in descriptor) || typeof descriptor.value !== "string" || !ids.has(descriptor.value) || seen.has(descriptor.value))
        throw new TypeError("Invalid renamed-name destination worksheet.");
      budget.charge("maxExpressionSteps", descriptor.value.length);
      seen.add(descriptor.value); localSheetIds.push(descriptor.value);
    }
    destination = {hasWorkbookName: entry.hasWorkbookName, localSheetIds};
  }
  return ownData({kind: "renameName", ...(destination ? {destination} : {}), oldName: value.oldName.trim(), newName: value.newName.trim(),
    scope: scope.kind === "workbook" ? {kind: "workbook"} : {kind: "worksheet", sheetId: scope.sheetId as string},
    workbookName: value.workbookName, sheets});
}

export function renamedReferenceMatches(transform: Immutable<NameReferenceRename>, hostSheetId: string | undefined,
  qualifier: string | undefined, budget: CalculationBudget): boolean {
  budget.charge("maxDependencyEdges", transform.sheets.length + 1);
  if (hostSheetId !== undefined && !transform.sheets.some(sheet => sheet.id === hostSheetId))
    throw new TypeError("Missing defined-name rename host.");
  if (qualifier !== undefined) {
    if (qualifier === CURRENT_WORKBOOK_NAME_QUALIFIER) return transform.scope.kind === "workbook";
    const key = normalizeNamedRangeKey(qualifier), sheet = transform.sheets.find(sheet => normalizeNamedRangeKey(sheet.name) === key);
    return sheet ? transform.scope.kind === "worksheet" && transform.scope.sheetId === sheet.id
      : transform.scope.kind === "workbook" && transform.workbookName !== null && normalizeNamedRangeKey(transform.workbookName) === key;
  }
  if (transform.scope.kind === "worksheet") return hostSheetId === transform.scope.sheetId;
  return !transform.sheets.some(sheet => sheet.id === hostSheetId && sheet.hasLocalName);
}

export class NameReferenceCaptureError extends Error {}

export function rewriteRenamedNameReferences(formula: string, hostSheetId: string | undefined,
  transform: Immutable<NameReferenceRename>, budget: CalculationBudget, registry: FormulaFunctionRegistryReadView): string {
  budget.charge("maxExpressionSteps", formula.length + transform.oldName.length + transform.newName.length);
  const qualify = (qualifier: string | null, name: string) => {
    return `${serializeDefinedNameQualifier(qualifier ?? CURRENT_WORKBOOK_NAME_QUALIFIER)}!${serializeDefinedName(name)}`;
  };
  // Adding a local spelling must not capture an existing free global use of
  // that spelling. Do this before introducing the renamed local references.
  if (transform.destination?.hasWorkbookName && transform.scope.kind === "worksheet" && hostSheetId === transform.scope.sheetId
    && normalizeNamedRangeKey(transform.oldName) !== normalizeNamedRangeKey(transform.newName)) {
    formula = renameNamedRangeRefsInFormula(formula, transform.newName, transform.newName, {decimalSeparator: ".", functionRegistry: registry,
      shouldRename: reference => reference.qualifier === undefined,
      replacementForReference: reference => qualify(transform.workbookName, reference.name)});
  }
  return renameNamedRangeRefsInFormula(formula, transform.oldName, transform.newName, {decimalSeparator: ".", functionRegistry: registry,
    shouldRename: ({qualifier}) => renamedReferenceMatches(transform, hostSheetId, qualifier, budget),
    ...(transform.destination ? {replacementForReference: (reference: {qualifier?: string}, context: {replacementIsLexicallyBound: boolean}) => {
      if (reference.qualifier !== undefined) return serializeDefinedName(transform.newName);
      if (transform.scope.kind === "worksheet") {
        const sheetId = transform.scope.sheetId;
        return context.replacementIsLexicallyBound
          ? qualify(transform.sheets.find(sheet => sheet.id === sheetId)!.name, transform.newName)
          : serializeDefinedName(transform.newName);
      }
      budget.charge("maxDependencyEdges", transform.destination!.localSheetIds.length);
      return context.replacementIsLexicallyBound || transform.destination!.localSheetIds.includes(hostSheetId ?? "")
        ? qualify(transform.workbookName, transform.newName) : serializeDefinedName(transform.newName);
    }} : {})});
}
