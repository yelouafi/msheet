import type { ASTNode } from "../ast";
import type { CellValue } from "../../core/types";
import type { EvalContext } from "../evaluator";
import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { isNumericValue } from "../../numeric";
import { coerceScalarToText } from "../coercion";
import { parse } from "../parser";
import {
  createReferenceValue,
  isArrayLikeValue,
  isReferenceValue,
  materializeFormulaResult,
  type FormulaReferenceValue,
  type FormulaResult,
} from "../reference-value";
import { tokenize } from "../tokenizer";

// -----------------------------------------------------------------------------
// Range / reference plumbing
// -----------------------------------------------------------------------------
//
// The D-functions take three *range* arguments (database, field, criteria).
// They are not wired through the generic scalar-lifting wrapper.
//
// We mirror the same pattern used by other range-consuming families
// (see `resolveReferenceData` in `lookup.ts` and `resolveReferenceValue`
// in `aggregates.ts`): resolve the AST node directly when it is a `cellRef`
// or a `range`, otherwise fall back to evaluating it and expecting a
// reference-like FormulaResult.
// -----------------------------------------------------------------------------

function resolveReferenceData(
  arg: ASTNode,
  ctx: EvalContext,
): FormulaReferenceValue | SpreadsheetError {
  if (arg.type === "cellRef") {
    const sheet = arg.ref.sheet ?? ctx.currentSheet;
    return createReferenceValue({
      sheet,
      startRow: arg.ref.row,
      startCol: arg.ref.col,
      height: 1,
      width: 1,
      values: ctx.getRangeValues(
        sheet,
        arg.ref.row,
        arg.ref.col,
        arg.ref.row,
        arg.ref.col,
      ),
    });
  }

  if (arg.type === "range") {
    const sheet = arg.start.sheet ?? ctx.currentSheet;
    const startRow = Math.min(arg.start.row, arg.end.row);
    const endRow = Math.max(arg.start.row, arg.end.row);
    const startCol = Math.min(arg.start.col, arg.end.col);
    const endCol = Math.max(arg.start.col, arg.end.col);
    return createReferenceValue({
      sheet,
      startRow,
      startCol,
      height: (endRow - startRow) + 1,
      width: (endCol - startCol) + 1,
      values: ctx.getRangeValues(sheet, startRow, startCol, endRow, endCol),
    });
  }

  return new SpreadsheetError(ErrorType.VALUE);
}

interface ResolvedRangeArg {
  values: CellValue[][];
  reference: FormulaReferenceValue | null;
}

function resolveRangeArg(
  arg: ASTNode,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): ResolvedRangeArg | SpreadsheetError {
  const direct = resolveReferenceData(arg, ctx);
  if (!isError(direct)) {
    return { values: direct.values, reference: direct };
  }

  const evaluated = evaluate(arg, ctx);
  if (isError(evaluated)) return evaluated;
  if (isReferenceValue(evaluated)) {
    return { values: evaluated.values, reference: evaluated };
  }
  if (isArrayLikeValue(evaluated)) {
    return { values: evaluated.values, reference: null };
  }
  return new SpreadsheetError(ErrorType.VALUE);
}

// -----------------------------------------------------------------------------
// Criteria evaluator (shared by all 12 D-functions)
// -----------------------------------------------------------------------------
//
// Shape:
//
//   buildCriteriaMatcher(criteriaRange, headers, ctx) -> (row) => boolean
//
// Internally:
//   1. The first row of the criteria range is the header row.
//   2. Each header cell is mapped to the matching column index in the
//      database headers (case-insensitive). Mismatches => #VALUE!.
//   3. For every remaining criteria row we build an array of per-column
//      `CellPredicate`s. A blank cell in a criteria row means "match
//      anything" for that column.
//   4. A database row matches if ANY criteria row matches (OR across rows),
//      and a criteria row matches if ALL of its per-column predicates match
//      (AND across cells).
//
// Each cell predicate is derived from `parseCriteriaCell`:
//   - explicit comparator prefix:   `=`, `<>`, `>`, `<`, `>=`, `<=`
//   - otherwise default comparator is `=`
//   - =TRUE / =FALSE / TRUE / FALSE map to boolean matching
//   - purely numeric operand => numeric comparison
//   - otherwise string comparison with Excel-style wildcards
//     (`*` any, `?` single, `~` escape), case-insensitive
//
// Blank database cells never match a "not-blank" comparator predicate
// (>, <, >=, <=, <>, or =<value>) — only an explicitly blank criteria cell
// (match-all) admits them.
// -----------------------------------------------------------------------------

type Comparator = "=" | "<>" | ">" | "<" | ">=" | "<=";

type CellPredicate = (cell: CellValue) => boolean;

interface ParsedCriteria {
  comparator: Comparator;
  kind: "number" | "boolean" | "string";
  numberValue?: number;
  booleanValue?: boolean;
  stringValue?: string;
  wildcard?: RegExp | null;
}

function escapeRegExp(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function hasWildcard(text: string): boolean {
  let escaped = false;
  for (const ch of text) {
    if (escaped) {
      escaped = false;
      continue;
    }
    if (ch === "~") {
      escaped = true;
      continue;
    }
    if (ch === "*" || ch === "?") return true;
  }
  return false;
}

function compileWildcardPattern(pattern: string): RegExp {
  let regexSource = "";
  let escaped = false;
  for (const ch of pattern) {
    if (escaped) {
      regexSource += escapeRegExp(ch);
      escaped = false;
      continue;
    }
    if (ch === "~") {
      escaped = true;
      continue;
    }
    if (ch === "*") {
      regexSource += ".*";
      continue;
    }
    if (ch === "?") {
      regexSource += ".";
      continue;
    }
    regexSource += escapeRegExp(ch);
  }
  if (escaped) regexSource += escapeRegExp("~");
  return new RegExp(`^${regexSource}$`, "i");
}

function parseBooleanLiteral(text: string): boolean | null {
  const trimmed = text.trim().toUpperCase();
  if (trimmed === "TRUE") return true;
  if (trimmed === "FALSE") return false;
  return null;
}

function parseNumericLiteral(text: string): number | null {
  const trimmed = text.trim();
  if (trimmed === "") return null;
  // Reject hex / exotic inputs — Number() handles scientific notation / signs.
  if (!/^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/.test(trimmed)) return null;
  const n = Number(trimmed);
  return Number.isFinite(n) ? n : null;
}

function parseCriteriaCell(
  cell: CellValue,
  ctx: EvalContext,
): ParsedCriteria | null {
  // Blank criteria cell => match-all (signaled with `null` return).
  if (cell === null || cell === "") return null;

  if (typeof cell === "boolean") {
    return { comparator: "=", kind: "boolean", booleanValue: cell };
  }

  if (typeof cell === "number") {
    return { comparator: "=", kind: "number", numberValue: cell };
  }

  if (isNumericValue(cell)) {
    return {
      comparator: "=",
      kind: "number",
      numberValue: ctx.numeric.toApproxNumber(cell),
    };
  }

  if (isError(cell)) {
    // Error in the criteria cell => treat as a literal string comparison that
    // will never match a regular value.
    return {
      comparator: "=",
      kind: "string",
      stringValue: cell.toString(),
      wildcard: null,
    };
  }

  const text = coerceScalarToText(cell, ctx.numeric);
  if (text.trim() === "") return null;

  // Extract leading comparator.
  const match = text.match(/^(<=|>=|<>|=|<|>)(.*)$/s);
  let comparator: Comparator = "=";
  let operand = text;
  if (match) {
    comparator = match[1] as Comparator;
    operand = match[2];
  }

  const booleanLiteral = parseBooleanLiteral(operand);
  if (booleanLiteral !== null) {
    return { comparator, kind: "boolean", booleanValue: booleanLiteral };
  }

  const numericLiteral = parseNumericLiteral(operand);
  if (numericLiteral !== null) {
    return { comparator, kind: "number", numberValue: numericLiteral };
  }

  // Wildcard compilation only meaningful for = / <>.
  const wildcard =
    (comparator === "=" || comparator === "<>") && hasWildcard(operand)
      ? compileWildcardPattern(operand)
      : null;

  return {
    comparator,
    kind: "string",
    stringValue: operand,
    wildcard,
  };
}

function compareNumbers(
  comparator: Comparator,
  left: number,
  right: number,
): boolean {
  switch (comparator) {
    case "=":
      return left === right;
    case "<>":
      return left !== right;
    case ">":
      return left > right;
    case "<":
      return left < right;
    case ">=":
      return left >= right;
    case "<=":
      return left <= right;
  }
}

function compareStrings(
  comparator: Comparator,
  left: string,
  right: string,
): boolean {
  const l = left.toLowerCase();
  const r = right.toLowerCase();
  switch (comparator) {
    case "=":
      return l === r;
    case "<>":
      return l !== r;
    case ">":
      return l > r;
    case "<":
      return l < r;
    case ">=":
      return l >= r;
    case "<=":
      return l <= r;
  }
}

function cellToComparableNumber(
  cell: CellValue,
  ctx: EvalContext,
): number | null {
  if (typeof cell === "number") return cell;
  if (isNumericValue(cell)) return ctx.numeric.toApproxNumber(cell);
  if (typeof cell === "boolean") return cell ? 1 : 0;
  return null;
}

function buildCellPredicate(
  criteria: ParsedCriteria,
  ctx: EvalContext,
): CellPredicate {
  return (cell) => {
    if (cell === null || cell === "") {
      return criteria.kind === "string"
        && criteria.wildcard === null
        && criteria.stringValue === ""
        && criteria.comparator === "=";
    }
    if (isError(cell)) return false;

    switch (criteria.kind) {
      case "number": {
        const cmp = cellToComparableNumber(cell, ctx);
        if (cmp === null) return false;
        return compareNumbers(criteria.comparator, cmp, criteria.numberValue!);
      }
      case "boolean": {
        if (typeof cell !== "boolean") return false;
        return compareNumbers(
          criteria.comparator,
          cell ? 1 : 0,
          criteria.booleanValue ? 1 : 0,
        );
      }
      case "string": {
        if (typeof cell === "boolean") return false;
        const cellText = coerceScalarToText(cell, ctx.numeric);
        if (criteria.wildcard) {
          const matched = criteria.wildcard.test(cellText);
          return criteria.comparator === "=" ? matched : !matched;
        }
        return compareStrings(
          criteria.comparator,
          cellText,
          criteria.stringValue!,
        );
      }
    }
  };
}

// -----------------------------------------------------------------------------
// Header / field resolution
// -----------------------------------------------------------------------------

function headerMatches(headerCell: CellValue, target: string, ctx: EvalContext): boolean {
  if (headerCell === null) return false;
  const headerText = coerceScalarToText(headerCell, ctx.numeric);
  return headerText.trim().toLowerCase() === target.trim().toLowerCase();
}

function findHeaderIndex(
  headers: readonly CellValue[],
  name: string,
  ctx: EvalContext,
): number {
  for (let i = 0; i < headers.length; i += 1) {
    if (headerMatches(headers[i] ?? null, name, ctx)) return i;
  }
  return -1;
}

function resolveFieldIndex(
  fieldArg: ASTNode,
  headers: readonly CellValue[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): number | SpreadsheetError {
  const rawValue = evaluate(fieldArg, ctx);
  if (isError(rawValue)) return rawValue;
  const scalar = isArrayLikeValue(rawValue)
    ? materializeFormulaResult(rawValue)
    : rawValue;
  if (isError(scalar)) return scalar;

  // Excel allows a 1-based integer column index OR a header name string.
  // Booleans are rejected in Excel's field argument.
  if (typeof scalar === "boolean") {
    return new SpreadsheetError(ErrorType.VALUE);
  }

  if (typeof scalar === "number" || isNumericValue(scalar)) {
    const n =
      typeof scalar === "number" ? scalar : ctx.numeric.toApproxNumber(scalar);
    if (!Number.isFinite(n)) return new SpreadsheetError(ErrorType.VALUE);
    const idx = Math.trunc(n);
    if (idx < 1 || idx > headers.length) {
      return new SpreadsheetError(ErrorType.VALUE);
    }
    return idx - 1;
  }

  if (typeof scalar === "string") {
    if (scalar.trim() === "") return new SpreadsheetError(ErrorType.VALUE);
    // If the string is a numeric literal, treat it positionally.
    const numericLiteral = parseNumericLiteral(scalar);
    if (numericLiteral !== null) {
      const idx = Math.trunc(numericLiteral);
      if (idx < 1 || idx > headers.length) {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      return idx - 1;
    }
    const idx = findHeaderIndex(headers, scalar, ctx);
    if (idx < 0) return new SpreadsheetError(ErrorType.VALUE);
    return idx;
  }

  // Blank / null field argument is rejected.
  return new SpreadsheetError(ErrorType.VALUE);
}

// -----------------------------------------------------------------------------
// Shared matcher factory
// -----------------------------------------------------------------------------

interface DatabaseShape {
  headers: readonly CellValue[];
  dataRows: readonly (readonly CellValue[])[];
  dataStartRow: number | null;
  sheet: string | null;
}

function splitDatabase(range: ResolvedRangeArg): DatabaseShape | SpreadsheetError {
  const values = range.values;
  if (!values || values.length < 1) {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  const headers = values[0] ?? [];
  const dataRows = values.slice(1);
  return {
    headers,
    dataRows,
    dataStartRow: range.reference ? range.reference.startRow + 1 : null,
    sheet: range.reference?.sheet ?? null,
  };
}

type RowMatcher = (row: readonly CellValue[], rowOffset: number) => boolean;

interface CriteriaColumnDescriptor {
  kind: "field" | "formula";
  column: number | null;
}

type FormulaCriteriaEvaluator = (rowOffset: number) => boolean;

function shiftCellRefsByRowOffset(node: ASTNode, rowOffset: number): ASTNode {
  switch (node.type) {
    case "cellRef":
      return {
        ...node,
        ref: {
          ...node.ref,
          row: node.ref.absRow ? node.ref.row : node.ref.row + rowOffset,
        },
      };
    case "range":
      return {
        ...node,
        start: {
          ...node.start,
          row: node.start.absRow ? node.start.row : node.start.row + rowOffset,
        },
        end: {
          ...node.end,
          row: node.end.absRow ? node.end.row : node.end.row + rowOffset,
        },
      };
    case "referenceRange":
      return {
        ...node,
        start: {
          ...node.start,
          row: node.start.absRow ? node.start.row : node.start.row + rowOffset,
        },
        end: shiftCellRefsByRowOffset(node.end, rowOffset),
      };
    case "binaryOp":
      return {
        ...node,
        left: shiftCellRefsByRowOffset(node.left, rowOffset),
        right: shiftCellRefsByRowOffset(node.right, rowOffset),
      };
    case "unaryOp":
    case "postfixOp":
      return {
        ...node,
        operand: shiftCellRefsByRowOffset(node.operand, rowOffset),
      };
    case "functionCall":
      return {
        ...node,
        args: node.args.map((arg) => shiftCellRefsByRowOffset(arg, rowOffset)),
      };
    case "call":
      return {
        ...node,
        callee: shiftCellRefsByRowOffset(node.callee, rowOffset),
        args: node.args.map((arg) => shiftCellRefsByRowOffset(arg, rowOffset)),
      };
    case "arrayConstant":
      return {
        ...node,
        rows: node.rows.map((row) =>
          row.map((cell) => shiftCellRefsByRowOffset(cell, rowOffset))),
      };
    default:
      return node;
  }
}

function buildFormulaCriteriaEvaluator(
  input: string,
  sheet: string,
  baseRow: number,
  baseCol: number,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): FormulaCriteriaEvaluator | SpreadsheetError {
  try {
    const source = input.startsWith("=") ? input.slice(1) : input;
    const ast = parse(tokenize(source));
    return (rowOffset) => {
      const shiftedAst = shiftCellRefsByRowOffset(ast, rowOffset);
      const result = evaluate(shiftedAst, {
        ...ctx,
        currentSheet: sheet,
        currentCell: { row: baseRow + rowOffset, col: baseCol },
      });
      if (isError(result)) return false;
      const scalar = isArrayLikeValue(result)
        ? materializeFormulaResult(result)
        : result;
      if (isError(scalar)) return false;
      if (typeof scalar === "boolean") return scalar;
      if (typeof scalar === "number") return scalar !== 0;
      if (isNumericValue(scalar)) {
        return ctx.numeric.toApproxNumber(scalar) !== 0;
      }
      if (typeof scalar === "string") {
        const normalized = scalar.trim().toUpperCase();
        if (normalized === "TRUE") return true;
        if (normalized === "FALSE") return false;
      }
      return false;
    };
  } catch {
    return new SpreadsheetError(ErrorType.VALUE);
  }
}

function buildCriteriaMatcher(
  criteriaRange: ResolvedRangeArg,
  dbHeaders: readonly CellValue[],
  dataStartRow: number | null,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): RowMatcher | SpreadsheetError {
  const criteriaValues = criteriaRange.values;
  if (!criteriaValues || criteriaValues.length < 1) {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  const criteriaHeaders = criteriaValues[0] ?? [];
  const criteriaDataRows = criteriaValues.slice(1);

  const columnMap: CriteriaColumnDescriptor[] = [];
  for (let c = 0; c < criteriaHeaders.length; c += 1) {
    const header = criteriaHeaders[c] ?? null;
    if (header === null || header === "") {
      columnMap.push({ kind: "formula", column: null });
      continue;
    }
    const headerText = coerceScalarToText(header, ctx.numeric);
    if (headerText.trim() === "") {
      columnMap.push({ kind: "formula", column: null });
      continue;
    }
    const dbIndex = findHeaderIndex(dbHeaders, headerText, ctx);
    columnMap.push(
      dbIndex < 0
        ? { kind: "formula", column: null }
        : { kind: "field", column: dbIndex },
    );
  }

  // If there are no criteria data rows, Excel treats the criteria block as
  // "match every row" (the single header-only criteria range is common).
  if (criteriaDataRows.length === 0) {
    return () => true;
  }

  const rowPredicates: Array<{
    staticPredicates: Array<{ column: number; test: CellPredicate }>;
    formulaPredicates: FormulaCriteriaEvaluator[];
  }> = [];
  for (let criteriaRowIndex = 0; criteriaRowIndex < criteriaDataRows.length; criteriaRowIndex += 1) {
    const criteriaRow = criteriaDataRows[criteriaRowIndex];
    const preds: Array<{ column: number; test: CellPredicate }> = [];
    const formulaPredicates: FormulaCriteriaEvaluator[] = [];
    let rowHasAnyPredicate = false;
    for (let c = 0; c < columnMap.length; c += 1) {
      const descriptor = columnMap[c];
      const rawCell = criteriaRow[c] ?? null;
      if (descriptor.kind === "field") {
        const parsed = parseCriteriaCell(rawCell, ctx);
        if (parsed === null) continue;
        rowHasAnyPredicate = true;
        preds.push({ column: descriptor.column!, test: buildCellPredicate(parsed, ctx) });
        continue;
      }

      const criteriaAbsRow = criteriaRange.reference
        ? criteriaRange.reference.startRow + 1 + criteriaRowIndex
        : null;
      const criteriaAbsCol = criteriaRange.reference
        ? criteriaRange.reference.startCol + c
        : null;
      const criteriaInput =
        criteriaRange.reference && ctx.getCellInput && criteriaAbsRow !== null && criteriaAbsCol !== null
          ? ctx.getCellInput(criteriaRange.reference.sheet, criteriaAbsRow, criteriaAbsCol)
          : null;
      if (criteriaInput && criteriaInput.startsWith("=") && dataStartRow !== null) {
        const formulaPredicate = buildFormulaCriteriaEvaluator(
          criteriaInput,
          criteriaRange.reference!.sheet,
          criteriaAbsRow!,
          criteriaAbsCol!,
          ctx,
          evaluate,
        );
        if (isError(formulaPredicate)) return formulaPredicate;
        rowHasAnyPredicate = true;
        formulaPredicates.push(formulaPredicate);
        continue;
      }
      if (typeof rawCell === "boolean") {
        rowHasAnyPredicate = true;
        formulaPredicates.push(() => rawCell);
        continue;
      }
    }
    if (!rowHasAnyPredicate) {
      // Excel: a completely blank criteria row matches every database row.
      rowPredicates.push({ staticPredicates: [], formulaPredicates: [] });
      continue;
    }
    rowPredicates.push({ staticPredicates: preds, formulaPredicates });
  }

  return (row, rowOffset) => {
    // OR across rows.
    for (const predicates of rowPredicates) {
      // Empty predicate list => match-all.
      let rowMatches = true;
      for (const p of predicates.staticPredicates) {
        const cell = row[p.column] ?? null;
        if (!p.test(cell)) {
          rowMatches = false;
          break;
        }
      }
      if (!rowMatches) continue;
      for (const formulaPredicate of predicates.formulaPredicates) {
        if (!formulaPredicate(rowOffset)) {
          rowMatches = false;
          break;
        }
      }
      if (rowMatches) return true;
    }
    return false;
  };
}

// -----------------------------------------------------------------------------
// Core: collect matching field values
// -----------------------------------------------------------------------------

interface MatchedValues {
  values: CellValue[];
  numericValues: number[];
  matchCount: number;
  fieldOmitted: boolean;
}

function collectMatchedFieldValues(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
  options: { allowOmittedField?: boolean } = {},
): MatchedValues | SpreadsheetError {
  if (args.length !== 3) return new SpreadsheetError(ErrorType.VALUE);

  const dbRange = resolveRangeArg(args[0], ctx, evaluate);
  if (isError(dbRange)) return dbRange;
  const shape = splitDatabase(dbRange);
  if (isError(shape)) return shape;

  let fieldOmitted = false;
  let fieldIndex: number | SpreadsheetError;
  if (options.allowOmittedField && args[1]?.type === "omitted") {
    fieldOmitted = true;
    fieldIndex = 0;
  } else {
    fieldIndex = resolveFieldIndex(args[1], shape.headers, ctx, evaluate);
  }
  if (isError(fieldIndex)) return fieldIndex;

  const criteriaRange = resolveRangeArg(args[2], ctx, evaluate);
  if (isError(criteriaRange)) return criteriaRange;

  const matcher = buildCriteriaMatcher(
    criteriaRange,
    shape.headers,
    shape.dataStartRow,
    ctx,
    evaluate,
  );
  if (isError(matcher)) return matcher;

  const values: CellValue[] = [];
  const numericValues: number[] = [];
  let matchCount = 0;
  for (let rowIndex = 0; rowIndex < shape.dataRows.length; rowIndex += 1) {
    const row = shape.dataRows[rowIndex];
    if (!matcher(row, rowIndex)) continue;
    matchCount += 1;
    if (fieldOmitted) continue;
    const cell = row[fieldIndex as number] ?? null;
    if (isError(cell)) return cell;
    values.push(cell);
    const cmp = cellToComparableNumber(cell, ctx);
    if (cmp !== null) numericValues.push(cmp);
  }

  return { values, numericValues, matchCount, fieldOmitted };
}

// -----------------------------------------------------------------------------
// Per-function implementations
// -----------------------------------------------------------------------------

function nonEmpty(cell: CellValue): boolean {
  if (cell === null) return false;
  if (typeof cell === "string" && cell === "") return false;
  return true;
}

function implDCOUNT(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): FormulaResult {
  const collected = collectMatchedFieldValues(
    args,
    ctx,
    evaluate,
    { allowOmittedField: true },
  );
  if (isError(collected)) return collected;
  if (collected.fieldOmitted) {
    return ctx.numeric.fromNumber(collected.matchCount);
  }
  return ctx.numeric.fromNumber(collected.numericValues.length);
}

function implDCOUNTA(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): FormulaResult {
  const collected = collectMatchedFieldValues(
    args,
    ctx,
    evaluate,
    { allowOmittedField: true },
  );
  if (isError(collected)) return collected;
  if (collected.fieldOmitted) {
    return ctx.numeric.fromNumber(collected.matchCount);
  }
  let count = 0;
  for (const v of collected.values) {
    if (nonEmpty(v)) count += 1;
  }
  return ctx.numeric.fromNumber(count);
}

function implDSUM(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): FormulaResult {
  const collected = collectMatchedFieldValues(args, ctx, evaluate);
  if (isError(collected)) return collected;
  let total = 0;
  for (const n of collected.numericValues) total += n;
  return ctx.numeric.fromNumber(total);
}

function implDAVERAGE(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): FormulaResult {
  const collected = collectMatchedFieldValues(args, ctx, evaluate);
  if (isError(collected)) return collected;
  if (collected.numericValues.length === 0) {
    return new SpreadsheetError(ErrorType.DIV0);
  }
  let total = 0;
  for (const n of collected.numericValues) total += n;
  return ctx.numeric.fromNumber(total / collected.numericValues.length);
}

function implDMAX(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): FormulaResult {
  const collected = collectMatchedFieldValues(args, ctx, evaluate);
  if (isError(collected)) return collected;
  if (collected.numericValues.length === 0) return ctx.numeric.fromNumber(0);
  let best = collected.numericValues[0];
  for (let i = 1; i < collected.numericValues.length; i += 1) {
    if (collected.numericValues[i] > best) best = collected.numericValues[i];
  }
  return ctx.numeric.fromNumber(best);
}

function implDMIN(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): FormulaResult {
  const collected = collectMatchedFieldValues(args, ctx, evaluate);
  if (isError(collected)) return collected;
  if (collected.numericValues.length === 0) return ctx.numeric.fromNumber(0);
  let best = collected.numericValues[0];
  for (let i = 1; i < collected.numericValues.length; i += 1) {
    if (collected.numericValues[i] < best) best = collected.numericValues[i];
  }
  return ctx.numeric.fromNumber(best);
}

function implDPRODUCT(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): FormulaResult {
  const collected = collectMatchedFieldValues(args, ctx, evaluate);
  if (isError(collected)) return collected;
  if (collected.numericValues.length === 0) return ctx.numeric.fromNumber(0);
  let product = 1;
  for (const n of collected.numericValues) product *= n;
  return ctx.numeric.fromNumber(product);
}

function implDGET(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): FormulaResult {
  const collected = collectMatchedFieldValues(args, ctx, evaluate);
  if (isError(collected)) return collected;
  // Count only non-empty field values as matches (Excel behavior): zero
  // non-empty matches => #VALUE!, more than one => #NUM!.
  const nonEmptyValues = collected.values.filter(nonEmpty);
  if (nonEmptyValues.length === 0) return new SpreadsheetError(ErrorType.VALUE);
  if (nonEmptyValues.length > 1) return new SpreadsheetError(ErrorType.NUM);
  const single = nonEmptyValues[0];
  // Normalize raw number cells into the numeric backend's representation
  // so scalar results remain comparable with direct numeric returns.
  if (typeof single === "number") return ctx.numeric.fromNumber(single);
  return single;
}

function sampleVariance(nums: readonly number[]): number {
  const n = nums.length;
  let mean = 0;
  for (const v of nums) mean += v;
  mean /= n;
  let acc = 0;
  for (const v of nums) {
    const diff = v - mean;
    acc += diff * diff;
  }
  return acc / (n - 1);
}

function populationVariance(nums: readonly number[]): number {
  const n = nums.length;
  let mean = 0;
  for (const v of nums) mean += v;
  mean /= n;
  let acc = 0;
  for (const v of nums) {
    const diff = v - mean;
    acc += diff * diff;
  }
  return acc / n;
}

function implDVAR(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): FormulaResult {
  const collected = collectMatchedFieldValues(args, ctx, evaluate);
  if (isError(collected)) return collected;
  if (collected.numericValues.length < 2) {
    return new SpreadsheetError(ErrorType.DIV0);
  }
  return ctx.numeric.fromNumber(sampleVariance(collected.numericValues));
}

function implDVARP(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): FormulaResult {
  const collected = collectMatchedFieldValues(args, ctx, evaluate);
  if (isError(collected)) return collected;
  if (collected.numericValues.length < 1) {
    return new SpreadsheetError(ErrorType.DIV0);
  }
  return ctx.numeric.fromNumber(populationVariance(collected.numericValues));
}

function implDSTDEV(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): FormulaResult {
  const collected = collectMatchedFieldValues(args, ctx, evaluate);
  if (isError(collected)) return collected;
  if (collected.numericValues.length < 2) {
    return new SpreadsheetError(ErrorType.DIV0);
  }
  return ctx.numeric.fromNumber(Math.sqrt(sampleVariance(collected.numericValues)));
}

function implDSTDEVP(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): FormulaResult {
  const collected = collectMatchedFieldValues(args, ctx, evaluate);
  if (isError(collected)) return collected;
  if (collected.numericValues.length < 1) {
    return new SpreadsheetError(ErrorType.DIV0);
  }
  return ctx.numeric.fromNumber(
    Math.sqrt(populationVariance(collected.numericValues)),
  );
}

// -----------------------------------------------------------------------------
// Exported registry
// -----------------------------------------------------------------------------

export const DATABASE_FUNCTIONS: FormulaFunctionDefinition[] = [
  {
    id: "daverage",
    canonicalName: "DAVERAGE",
    category: "database",
    localizedNames: {
      en: ["DAVERAGE"],
      fr: ["BDMOYENNE"],
    },
    impl: implDAVERAGE,
  },
  {
    id: "dcount",
    canonicalName: "DCOUNT",
    category: "database",
    localizedNames: {
      en: ["DCOUNT"],
      fr: ["BDNB"],
    },
    impl: implDCOUNT,
  },
  {
    id: "dcounta",
    canonicalName: "DCOUNTA",
    category: "database",
    localizedNames: {
      en: ["DCOUNTA"],
      fr: ["BDNBVAL"],
    },
    impl: implDCOUNTA,
  },
  {
    id: "dget",
    canonicalName: "DGET",
    category: "database",
    localizedNames: {
      en: ["DGET"],
      fr: ["BDLIRE"],
    },
    impl: implDGET,
  },
  {
    id: "dmax",
    canonicalName: "DMAX",
    category: "database",
    localizedNames: {
      en: ["DMAX"],
      fr: ["BDMAX"],
    },
    impl: implDMAX,
  },
  {
    id: "dmin",
    canonicalName: "DMIN",
    category: "database",
    localizedNames: {
      en: ["DMIN"],
      fr: ["BDMIN"],
    },
    impl: implDMIN,
  },
  {
    id: "dproduct",
    canonicalName: "DPRODUCT",
    category: "database",
    localizedNames: {
      en: ["DPRODUCT"],
      fr: ["BDPRODUIT"],
    },
    impl: implDPRODUCT,
  },
  {
    id: "dstdev",
    canonicalName: "DSTDEV",
    category: "database",
    localizedNames: {
      en: ["DSTDEV"],
      fr: ["BDECARTYPE"],
    },
    impl: implDSTDEV,
  },
  {
    id: "dstdevp",
    canonicalName: "DSTDEVP",
    category: "database",
    localizedNames: {
      en: ["DSTDEVP"],
      fr: ["BDECARTYPEP"],
    },
    impl: implDSTDEVP,
  },
  {
    id: "dsum",
    canonicalName: "DSUM",
    category: "database",
    localizedNames: {
      en: ["DSUM"],
      fr: ["BDSOMME"],
    },
    impl: implDSUM,
  },
  {
    id: "dvar",
    canonicalName: "DVAR",
    category: "database",
    localizedNames: {
      en: ["DVAR"],
      fr: ["BDVAR"],
    },
    impl: implDVAR,
  },
  {
    id: "dvarp",
    canonicalName: "DVARP",
    category: "database",
    localizedNames: {
      en: ["DVARP"],
      fr: ["BDVARP"],
    },
    impl: implDVARP,
  },
];
