import {collectRuntimeXlsxAuxiliaryNames} from "./runtime-xlsx-auxiliary-names";
import {tokenize} from "@msheet/formula/tokenizer";
import {TokenType} from "@msheet/formula/tokens";
import {getFormulaInputParts} from "@msheet/formula-language";
import type {ParsedXlsxWorkbook} from "./xlsx-codec";
import type {WarningBag} from "./xlsx-codec-shared";

/** The bridge document is an owned export copy. XLSX has no portable local
 * workbook qualifier, so use globally unique defined-name aliases to retain
 * explicit global binding even when the original name is shadowed locally. */
export function rewriteWorkbookQualifiedNames(document: ParsedXlsxWorkbook["document"], workbookName: string | null, warnings: WarningBag): void {
  if (!workbookName) return;
  const qualifier = workbookName.toUpperCase();
  const names = document.namedRanges ??= {};
  const globals = new Map(Object.values(names).filter(name => name.scope?.kind !== "worksheet").map(name => [name.name.toUpperCase(), name]));
  const occupied = new Set([...Object.values(names).map(name => name.name.toUpperCase()), ...Object.values(document.tables ?? {}).map(table => table.name.toUpperCase())]);
  for (const spelling of collectRuntimeXlsxAuxiliaryNames(document)) occupied.add(spelling.toUpperCase());
  const aliases = new Map<string, string>();
  let sequence = 0;
  function alias(name: string): string | undefined {
    const key = name.toUpperCase(), source = globals.get(key);
    if (!source) return undefined;
    const existing = aliases.get(key);
    if (existing) return existing;
    let target: string;
    do {target = `_msheet_global_${++sequence}`;} while (occupied.has(target.toUpperCase()));
    occupied.add(target.toUpperCase()); aliases.set(key, target);
    // Names are keyed by owner ID, which can differ from their display name.
    let id = target;
    while (Object.hasOwn(names, id)) id += "_";
    names[id] = {...source, name: target, scope: {kind: "workbook"}};
    return target;
  }
  function rewrite(input: string): string {
    const parts = getFormulaInputParts(input);
    if (!parts) return input;
    let tokens;
    try {tokens = tokenize(parts.expression, {decimalSeparator: "."});} catch {return input;}
    let cursor = 0, result = "";
    for (let index = 0; index < tokens.length - 2; index++) {
      const owner = tokens[index], bang = tokens[index + 1], name = tokens[index + 2];
      if (owner.type !== TokenType.Identifier || owner.value.toUpperCase() !== qualifier
        || bang.type !== TokenType.Exclamation || name.type !== TokenType.Identifier) continue;
      const target = alias(name.value);
      if (!target) continue;
      result += parts.expression.slice(cursor, owner.position) + target;
      cursor = name.position + (name.sourceLength ?? name.value.length);
      index += 2;
    }
    return cursor ? input.slice(0, parts.prefixIndex + 1) + result + parts.expression.slice(cursor) : input;
  }
  // Rule formulas occur in several nested operands/thresholds. Restrict this
  // traversal to rule collections and the canonical formula property: user
  // messages, string literals and unrelated cell input are never rewritten.
  function ruleFormulas(value: unknown): void {
    if (!value || typeof value !== "object") return;
    for (const [key, child] of Object.entries(value)) {
      if (key === "formula" && typeof child === "string") (value as Record<string, unknown>)[key] = rewrite(child);
      else ruleFormulas(child);
    }
  }
  for (const sheet of Object.values(document.sheets)) {
    for (const cell of Object.values(sheet.cells)) if (cell.source?.kind === "formula") cell.input = rewrite(cell.input);
    ruleFormulas(sheet.conditionalFormats); ruleFormulas(sheet.dataValidationRules);
  }
  for (const table of Object.values(document.tables ?? {})) for (const column of table.columns) {
    if (column.calculatedFormula) column.calculatedFormula = rewrite(column.calculatedFormula);
    if (column.total?.customFormula) column.total.customFormula = rewrite(column.total.customFormula);
  }
  // Rewriting a defined name can allocate another alias. Process those too,
  // without revisiting earlier names or looping on circular definitions.
  const visited = new Set<string>();
  while (Object.keys(names).some(id => !visited.has(id))) for (const [id, name] of Object.entries(names)) {
    if (visited.has(id)) continue;
    visited.add(id);
    if (name.refersTo) name.refersTo = rewrite(name.refersTo);
  }
  if (aliases.size) warnings.add("named-ranges", "Explicit workbook-qualified names were exported using auxiliary global defined names to preserve their binding.");
}
