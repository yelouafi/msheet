import {getFormulaInputParts, serializeSheetName} from "@msheet/formula-language";
import {tokenize} from "@msheet/formula/tokenizer";
import {TokenType} from "@msheet/formula/tokens";
import type {ParsedXlsxWorkbook} from "./xlsx-codec";

/** Visit only formula-bearing fields on the detached format bridge. */
export function* planMapRuntimeXlsxFormulas(document:ParsedXlsxWorkbook["document"],rewrite:(input:string)=>string):Generator<void, void, unknown> {
  function rules(value:unknown):void {
    if(!value || typeof value!=="object")return;
    for(const [key,child] of Object.entries(value)) {
      if(key==="formula" && typeof child==="string")(value as Record<string,unknown>)[key]=rewrite(child);
      else rules(child);
    }
  }
  let work = 0;
  for(const sheet of Object.values(document.sheets)) {
    yield;
    for(const cell of Object.values(sheet.cells)) {
      if (++work % 1024 === 0) yield;
      if(cell.source?.kind==="formula")cell.input=rewrite(cell.input);
    }
    rules(sheet.conditionalFormats);rules(sheet.dataValidationRules);
  }
  for(const table of Object.values(document.tables??{}))for(const column of table.columns) {
    if(column.calculatedFormula)column.calculatedFormula=rewrite(column.calculatedFormula);
    if(column.total?.customFormula)column.total.customFormula=rewrite(column.total.customFormula);
  }
  // A rewrite may allocate auxiliary defined names; visit each once.
  const names=document.namedRanges??{},visited=new Set<string>();
  while(Object.keys(names).some(id=>!visited.has(id)))for(const [id,name] of Object.entries(names)) {
    if(visited.has(id))continue;visited.add(id);
    if(name.refersTo)name.refersTo=rewrite(name.refersTo);
  }
}

export function mapFormulaExpression(input:string,convert:(expression:string)=>string):string {
  const parts=getFormulaInputParts(input);
  return parts ? input.slice(0,parts.prefixIndex+1)+convert(parts.expression) : input;
}

/** Bind with XLSX's comparison before repairing names for the runtime. Runtime
 * uppercasing would redirect references to distinct source sheets such as ß/SS.
 */
export function renameXlsxSheetReferences(input: string, oldName: string, newName: string): string {
  const key = oldName.normalize("NFC").toLowerCase();
  return mapFormulaExpression(input, expression => {
    let tokens;
    try {tokens = tokenize(expression, {decimalSeparator: "."});} catch {return expression;}
    let cursor = 0, result = "";
    for (let index = 0; index < tokens.length - 1; index++) {
      const token = tokens[index];
      if (token.type !== TokenType.Identifier || tokens[index + 1].type !== TokenType.Exclamation
        || token.value.normalize("NFC").toLowerCase() !== key) continue;
      result += expression.slice(cursor, token.position) + serializeSheetName(newName);
      cursor = token.position + (token.sourceLength ?? token.value.length);
    }
    return cursor ? result + expression.slice(cursor) : expression;
  });
}

export function mapRuntimeXlsxFormulas(...args: Parameters<typeof planMapRuntimeXlsxFormulas>): void {
  const plan = planMapRuntimeXlsxFormulas(...args);
  while (!plan.next().done) { /* Synchronous driver of the same mapping. */ }
}
