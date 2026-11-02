import type {ASTNode} from "@msheet/formula/ast";
import {parse} from "@msheet/formula/parser";
import {tokenize} from "@msheet/formula/tokenizer";
import {cellKey, colToLetter} from "@msheet/core/cell-address";
import type {DecodedXlsxCoreWorkbook} from "@msheet/xlsx";
import type {ParsedXlsxWorkbook} from "./xlsx-codec";
import {WarningBag} from "./xlsx-codec-shared";

type Context = "scalar" | "range" | "arithmetic";
type Shape = "scalar" | "reference" | "array";
type Expression = {text: string; shape: Shape; selectedReference?: boolean};

/** Excel's ordinary cell formulas use IIE, not array evaluation. Lower only
 * verified expression contexts to explicit @; array records never enter here.
 * Function parameter coercion metadata is not an Excel IIE argument contract. */
export function lowerLegacyCellFormula(input: string): string | null {
  const source = input.slice(1);
  const root = parseLegacy(source);
  if (!root) return null;
  function visit(node: ASTNode, context: Context): Expression | null {
    let shape: Shape = "scalar";
    let selectedReference = false;
    let children: {node: ASTNode; value: Expression}[] = [];
    const child = (node: ASTNode, context: Context) => {
      const value = visit(node, context);
      if (value) children.push({node, value});
      return value;
    };
    switch (node.type) {
      case "number": case "string": case "boolean": case "error": case "omitted": case "cellRef": break;
      case "range": shape = "reference"; break;
      case "arrayConstant": shape = "array"; break;
      case "unaryOp":
        // SINGLE/@ already specifies array evaluation of its operand. Moving
        // intersection inside it changes @SQRT(range) into SQRT(@range).
        if (node.op === "@") {selectedReference = true; break;}
        {const value = child(node.operand, context === "scalar" ? "scalar" : "arithmetic");
          if (!value) return null; shape = value.shape === "array" ? "array" : "scalar";}
        break;
      case "postfixOp":
        if (node.op !== "%") return null;
        {const value = child(node.operand, context === "scalar" ? "scalar" : "arithmetic");
          if (!value) return null; shape = value.shape === "array" ? "array" : "scalar";}
        break;
      case "binaryOp": {
        const mode = context === "scalar" ? "scalar" : "arithmetic";
        const left = child(node.left, mode), right = child(node.right, mode);
        if (!left || !right) return null;
        // The existing binary consumer cannot broadcast a selected 1x1
        // reference against a value array. Keep that runtime fix separate.
        if (left.shape === "array" && right.selectedReference || right.shape === "array" && left.selectedReference) return null;
        shape = left.shape === "array" || right.shape === "array" ? "array" : "scalar";
        break;
      }
      case "call": case "functionCall": {
        if (node.type === "call" && (node.callee.type !== "name" || node.callee.qualifier !== undefined)) return null;
        const name = (node.type === "functionCall" ? node.sourceName : (node.callee as Extract<ASTNode, {type: "name"}>).name).toUpperCase(), args = node.args;
        if (name === "SUMPRODUCT") break; // Verified force-array boundary.
        if (name === "SUM") {
          if (!args.every(arg => child(arg, "range"))) return null;
        } else if (name === "SQRT" || name === "ABS") {
          if (args.length !== 1 || !child(args[0], "scalar")) return null;
        } else if (name === "IF") {
          if (args.length < 2 || args.length > 3 || !["number", "boolean", "error"].includes(args[0].type)) return null;
          const branches = args.slice(1).map(arg => child(arg, "range"));
          if (branches.some(value => !value)) return null;
          // Mixed reference/value-array branches need a broader context model.
          if (branches.some(value => value!.shape === "array")) return null;
          if (branches.some(value => value!.shape === "reference")) shape = "reference";
          selectedReference = branches.some(value => value!.selectedReference);
        } else if (name === "INDEX") {
          if (args.length < 2 || args.length > 3 || !["cellRef", "range"].includes(args[0].type)) return null;
          if (!child(args[0], "range") || !args.slice(1).every(arg => child(arg, "scalar"))) return null;
          shape = "reference";
        } else if (name === "ROW") {
          if (args.length > 1 || args.length && !(["cellRef", "range"].includes(args[0].type) || args[0].type === "unaryOp" && args[0].op === "@")) return null;
          if (args.length) {
            if (!child(args[0], "range")) return null;
            // ROW's legacy result is scalar even inside SUM.
            shape = "array";
            context = "scalar";
          }
        } else if (name === "SEQUENCE") {
          if (args.length < 1 || args.length > 4 || !args.every(arg => child(arg, "scalar"))) return null;
          shape = "array";
        } else return null; // Unknown output risk, even without a range token.
        break;
      }
      default: return null;
    }
    children = children.sort((a, b) => a.node.span.start - b.node.span.start);
    let text = "", cursor = node.span.start;
    for (const item of children) {
      text += source.slice(cursor, item.node.span.start) + item.value.text;
      cursor = item.node.span.end;
    }
    text += source.slice(cursor, node.span.end);
    // Consumers may retain a 1x1 array after using a selected reference; carry
    // this conservative boundary through arithmetic and function wrappers.
    selectedReference ||= children.some(item => item.value.selectedReference);
    if (shape === "reference" && context !== "range" || shape === "array" && context === "scalar") {
      return {text: `@(${text})`, shape: "scalar", selectedReference: shape === "reference" || selectedReference};
    }
    return {text, shape, selectedReference};
  }
  const lowered = visit(root, "scalar");
  return lowered ? "=" + source.slice(0, root.span.start) + lowered.text + source.slice(root.span.end) : null;
}

function parseLegacy(source: string): ASTNode | null {
  try {return parse(tokenize(source));} catch {return null;}
}

const WHOLE_COLUMNS = /(^|[^\w.$])(\$?[A-Za-z]{1,3}):(\$?[A-Za-z]{1,3})(?![\w.(!])/g;
/** Diagnostic label only, deleted once the runtime calculates bare A:A. Swaps
 * those columns for explicit bounds; text in strings cannot cause a parse failure,
 * and the real parser must accept the result before the label is used. */
function usesOnlyUnsupportedWholeColumns(source: string): boolean {
  const text = source.replace(WHOLE_COLUMNS, "$1$2$$1:$3$$1048576");
  return text !== source && parseLegacy(text) !== null;
}

/** Cell-only pass: names, validation/CF and Pivot cache expressions have their
 * own evaluation contracts. Cached values play no part in choosing semantics. */
export function* planMapRuntimeXlsxLegacyCells(raw: DecodedXlsxCoreWorkbook, mapped: ParsedXlsxWorkbook["document"], warnings: WarningBag): Generator<void, void, unknown> {
  let work = 0;
  for (const [index, sheet] of raw.workbook.sheets.entries()) {
    yield;
    const target = mapped.sheets[mapped.sheetOrder[index]];
    let count = 0, wholeColumns = 0, unparsed = 0;
    const examples: string[] = [], wholeColumnExamples: string[] = [], unparsedExamples: string[] = [];
    const changed: {row: number; col: number}[] = [];
    for (const cell of sheet.cells) {
      if (++work % 1024 === 0) yield;
      if (cell.formula?.kind !== "ordinary") continue; // Shared formulas are already expanded by the decoder.
      const authored = target.cells[cellKey(cell.row, cell.col)];
      if (authored?.source?.kind !== "formula") continue;
      const lowered = lowerLegacyCellFormula(authored.input);
      if (lowered !== null) {
        if (lowered !== authored.input) changed.push(cell);
        authored.input = lowered;
      }
      else {
        const label = `${colToLetter(cell.col)}${cell.row + 1}`, source = authored.input.slice(1);
        // A parse failure is not an implicit-intersection finding.
        const [group, list] = parseLegacy(source) ? ["count", examples] as const
          : usesOnlyUnsupportedWholeColumns(source) ? ["wholeColumns", wholeColumnExamples] as const : ["unparsed", unparsedExamples] as const;
        if (group === "count") count++; else if (group === "wholeColumns") wholeColumns++; else unparsed++;
        if (list.length < 3) list.push(label);
      }
    }
    if (wholeColumns) warnings.add("unsupported-content", `${wholeColumns} formula(s) use whole-column references such as A:A, which msheet cannot calculate yet (for example ${wholeColumnExamples.join(", ")}); they and the cells that depend on them show #NAME?. Formulas were retained unchanged.`, sheet.name);
    if (unparsed) warnings.add("unsupported-content", `${unparsed} formula(s) were not checked for legacy implicit intersection because the import could not parse them (for example ${unparsedExamples.join(", ")}); formulas were retained unchanged.`, sheet.name);
    if (count) warnings.add("unsupported-content", `${count} legacy cell formula(s) use unverified implicit-intersection contexts (for example ${examples.join(", ")}); formulas were retained unchanged and may calculate differently.`, sheet.name);
    const templates: string[] = [];
    for (const table of sheet.tables ?? []) table.columns.forEach((column, index) => {
      if (changed.some(cell => cell.col === table.range.start.col + index
        && (column.calculatedFormula && cell.row >= table.range.start.row + Number(table.hasHeaders) && cell.row <= table.range.end.row - Number(table.showTotals)
          || column.totalFormula && table.showTotals && cell.row === table.range.end.row))) templates.push(`${table.name}[${column.name}]`);
    });
    if (templates.length) warnings.add("tables-and-filters", `Legacy implicit-intersection cells were normalized in ${templates.length} table formula column(s) (for example ${templates.slice(0, 3).join(", ")}); table formula templates were retained unchanged. Filling or expanding these columns remains unverified.`, sheet.name);
  }
}

export function mapRuntimeXlsxLegacyCells(...args: Parameters<typeof planMapRuntimeXlsxLegacyCells>): void {
  const plan = planMapRuntimeXlsxLegacyCells(...args);
  while (!plan.next().done) { /* Synchronous driver of the same mapping. */ }
}
