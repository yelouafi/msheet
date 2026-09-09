import type { StructuredReferenceNode } from "@msheet/formula/ast";
import type { AuthoredName as NamedRange } from "../model/workbook";
import type { NameFormulaReader } from "./name-formula-reader";
import { getNamedRangeScope, getNamedRangeStorageKey } from "@msheet/core/named-ranges";
import { getFormulaExpression, parse, type FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { tokenize } from "@msheet/formula/tokenizer";
import type { Immutable } from "../internal/owned-data";
import type { FormulaNameReference, FormulaReference } from "../model/formula-program";
import { collectFormulaDependencies, type FormulaLocation } from "./formula-order";
import { resolveStoredName } from "./names";

/** Expand syntactic names for ordering only. Evaluation still decides which
 * branches execute and which dependencies actually form a cycle. */
export function expandNameDependencies(input: {
  readonly nameFormulas: NameFormulaReader;
  readonly references: readonly FormulaNameReference[];
  readonly structuredReferences?: (references: readonly Immutable<StructuredReferenceNode>[], location: FormulaLocation) => readonly FormulaReference[];
  readonly names: Readonly<Record<string, Immutable<NamedRange>>>;
  readonly location: FormulaLocation;
  readonly sheetIdForName: (name: string) => string | undefined;
  readonly nameForSheetId: (id: string) => string | undefined;
  readonly workbookName: string | null;
  readonly registry: FormulaFunctionRegistryReadView;
  readonly chargeExpansion: () => void;
}): readonly FormulaReference[] {
  const pending = input.references.map(reference => ({ reference, sheetId: input.location.sheetId }));
  const visited = new Set<string>();
  const result: FormulaReference[] = [];
  while (pending.length) {
    const { reference, sheetId } = pending.pop()!;
    const defined = resolveStoredName(input.names, reference.name, sheetId, reference.qualifier, input.sheetIdForName, input.workbookName);
    if (!defined || defined.referenceError) continue;
    const key = JSON.stringify([getNamedRangeStorageKey(defined.name, getNamedRangeScope(defined)), sheetId]);
    if (visited.has(key)) continue;
    visited.add(key);
    input.chargeExpansion();
    if (defined.refersTo === undefined) {
      const sheet = input.nameForSheetId(defined.sheetId);
      if (sheet !== undefined) result.push({ sheet, top: defined.start.row, left: defined.start.col, bottom: defined.end.row, right: defined.end.col });
      continue;
    }
    const scope = getNamedRangeScope(defined);
    const evaluationSheetId = scope.kind === "worksheet" ? scope.sheetId : sheetId;
    const sheet = input.nameForSheetId(evaluationSheetId);
    if (sheet === undefined) continue;
    const formula = input.nameFormulas.resolve(defined, {sheetId, cell: input.location});
    if (formula === undefined) continue;
    const expression = getFormulaExpression(formula);
    if (expression === null) continue;
    let dependencies: ReturnType<typeof collectFormulaDependencies>;
    try { dependencies = collectFormulaDependencies(parse(tokenize(expression, {decimalSeparator: "."}), { functionRegistry: input.registry })); }
    catch { continue; }
    for (const dependency of dependencies.references) result.push({ ...dependency, sheet: dependency.sheet ?? sheet });
    if (input.structuredReferences) result.push(...input.structuredReferences(dependencies.structuredReferences, {...input.location, sheetId: evaluationSheetId}));
    for (const nested of dependencies.names) pending.push({ reference: nested, sheetId: evaluationSheetId });
  }
  return result;
}
