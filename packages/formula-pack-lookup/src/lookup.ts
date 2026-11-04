import {coerceScalarToLogical} from "@msheet/formula/coercion";
import type { CellValue } from "@msheet/core/types";
import { isCellCoordinate } from "@msheet/core/cell-address";
import type { ASTNode } from "@msheet/formula/ast";
import { createReferenceValue, type FormulaResult } from "@msheet/formula/reference-value";
import type { FormulaFunctionDefinition } from "@msheet/formula/function-definition";
import type { EvalContext } from "@msheet/formula/eval-context";
import { ErrorType, SpreadsheetError, isError } from "@msheet/core/errors";
import {
  defineCollectedVectorizedFormulaFunction,
} from "@msheet/formula/function-runner";
import type { ArrayLikeData } from "@msheet/formula/grid-runtime";
import {
  resolveArrayLikeOperand,
  resolveArrayLikeResultOperand,
} from "@msheet/formula/grid-runtime";
import {
  canSkipBlankTail,
  getLookupVectorInfo,
  getLookupVectorSource,
  resolveLookupTableOperand,
  type LookupTableSource,
  getScalarMatchMode,
  getXMatchMode,
  getScalarXMatchMode,
  getSearchMode,
  getScalarSearchMode,
  liftLookupIndexResult,
  resolveLookupIndex,
  resolveXLookupReturnValue,
} from "@msheet/formula/lookup-runtime";

/** The matched row of a whole return range, without reading the rest of it. */
function xlookupReturnRow(arg: Extract<ASTNode, { type: "range" }>, lookupLength: number, matchIndex: number, ctx: EvalContext): FormulaResult {
  if (!isCellCoordinate(arg.start.row, arg.start.col) || !isCellCoordinate(arg.end.row, arg.end.col)) return new SpreadsheetError(ErrorType.REF);
  const sheet = arg.start.sheet ?? ctx.currentSheet;
  const top = Math.min(arg.start.row, arg.end.row), bottom = Math.max(arg.start.row, arg.end.row);
  const left = Math.min(arg.start.col, arg.end.col), right = Math.max(arg.start.col, arg.end.col);
  if (bottom - top + 1 !== lookupLength) return new SpreadsheetError(ErrorType.VALUE);
  ctx.getRangeExtent?.(sheet, top, left, bottom, right); // The whole return range is a dependency.
  const row = top + matchIndex;
  return createReferenceValue({ sheet, startRow: row, startCol: left, height: 1, width: right - left + 1,
    values: ctx.getRangeValues(sheet, row, left, row, right) });
}

type LookupTableState = { table: ArrayLikeData; vector: CellValue[]; source?: LookupTableSource };

export const LOOKUP_FUNCTIONS: FormulaFunctionDefinition[] = [
  {
    id: "match",
    canonicalName: "MATCH",
    category: "lookup",
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 3) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const source = getLookupVectorSource(args[1], ctx, evaluate);
      if (isError(source)) return source;

      const lookupValue = evaluate(args[0], ctx);
      const modeValue = (!args[2] || args[2].type === "omitted")
        ? ctx.numeric.fromNumber(1)
        : evaluate(args[2], ctx);
      return liftLookupIndexResult(
        [lookupValue, modeValue],
        source.vector,
        ctx,
        (([, modeCell], innerCtx) => {
          const mode = getScalarMatchMode(modeCell ?? null, innerCtx);
          if (isError(mode)) return mode;
          return { kind: "match", mode };
        }),
        source.full,
      );
    },
  },
  defineCollectedVectorizedFormulaFunction<LookupTableState, EvalContext>(
    {
      id: "vlookup",
      canonicalName: "VLOOKUP",
      category: "lookup",
      parameters: [
        { kind: "scalar" },
        { kind: "count" },
        { kind: "scalar", optional: true, defaultValue: true },
      ],
    },
    (args, ctx, evaluate) => {
      if (args.length < 3 || args.length > 4) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const source = resolveLookupTableOperand(args[1], ctx, evaluate);
      if (isError(source)) return source;

      return {
        collected: {
          table: source.table,
          vector: source.table.values.map((row) => row[0] ?? null),
          source,
        },
        liftedArgs: [args[0], args[2], ...(args[3] ? [args[3]] : [])],
      };
    },
    (collected, [lookupValue, colIndexValue, approximateValue], ctx) => {
      const colIndex = colIndexValue as number;
      if (colIndex < 1) return new SpreadsheetError(ErrorType.VALUE);
      if (colIndex > collected.table.width) return new SpreadsheetError(ErrorType.REF);

      const approximate = coerceScalarToLogical(approximateValue as CellValue);
      if (isError(approximate)) return approximate;
      const search = { kind: "match", mode: approximate ? 1 : 0 } as const;
      let { table, vector } = collected;
      if (collected.source?.blankRows && !canSkipBlankTail(lookupValue as CellValue, search)) {
        const full = collected.source.full();
        if (isError(full)) return full;
        table = full; vector = full.values.map((row) => row[0] ?? null);
      }
      const matchIndex = resolveLookupIndex(
        lookupValue as CellValue,
        vector,
        search,
        ctx,
      );
      if (isError(matchIndex)) return matchIndex;

      return table.values[matchIndex]?.[colIndex - 1] ?? null;
    },
  ),
  defineCollectedVectorizedFormulaFunction<LookupTableState, EvalContext>(
    {
      id: "hlookup",
      canonicalName: "HLOOKUP",
      category: "lookup",
      parameters: [
        { kind: "scalar" },
        { kind: "count" },
        { kind: "scalar", optional: true, defaultValue: true },
      ],
    },
    (args, ctx, evaluate) => {
      if (args.length < 3 || args.length > 4) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const table = resolveArrayLikeOperand(args[1], ctx, evaluate);
      if (isError(table)) return table;

      return {
        collected: {
          table,
          vector: table.values[0] ?? [],
        },
        liftedArgs: [args[0], args[2], ...(args[3] ? [args[3]] : [])],
      };
    },
    ({ table, vector }, [lookupValue, rowIndexValue, approximateValue], ctx) => {
      const rowIndex = rowIndexValue as number;
      if (rowIndex < 1) return new SpreadsheetError(ErrorType.VALUE);
      if (rowIndex > table.height) return new SpreadsheetError(ErrorType.REF);

      const approximate = coerceScalarToLogical(approximateValue as CellValue);
      if (isError(approximate)) return approximate;
      const matchIndex = resolveLookupIndex(
        lookupValue as CellValue,
        vector,
        { kind: "match", mode: approximate ? 1 : 0 },
        ctx,
      );
      if (isError(matchIndex)) return matchIndex;

      return table.values[rowIndex - 1]?.[matchIndex] ?? null;
    },
  ),
  {
    id: "xmatch",
    canonicalName: "XMATCH",
    category: "lookup",
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 4) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const source = getLookupVectorSource(args[1], ctx, evaluate);
      if (isError(source)) return source;

      const lookupValue = evaluate(args[0], ctx);
      const matchModeValue = (!args[2] || args[2].type === "omitted")
        ? ctx.numeric.fromNumber(0)
        : evaluate(args[2], ctx);
      const searchModeValue = (!args[3] || args[3].type === "omitted")
        ? ctx.numeric.fromNumber(1)
        : evaluate(args[3], ctx);
      return liftLookupIndexResult(
        [lookupValue, matchModeValue, searchModeValue],
        source.vector,
        ctx,
        (([, matchModeCell, searchModeCell], innerCtx) => {
          const matchMode = getScalarXMatchMode(matchModeCell ?? null, innerCtx);
          if (isError(matchMode)) return matchMode;
          const searchMode = getScalarSearchMode(searchModeCell ?? null, innerCtx);
          if (isError(searchMode)) return searchMode;
          return { kind: "xmatch", matchMode, searchMode };
        }),
        source.full,
      );
    },
  },
  {
    id: "xlookup",
    canonicalName: "XLOOKUP",
    category: "lookup",
    impl: (args, ctx, evaluate) => {
      if (args.length < 3 || args.length > 6) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const source = resolveLookupTableOperand(args[1], ctx, evaluate);
      if (isError(source)) return source;
      const returnRange = source.blankRows && args[2]?.type === "range" ? args[2] : undefined;
      const returnArray = returnRange ? undefined : resolveArrayLikeResultOperand(args[2], ctx, evaluate);
      if (returnArray && isError(returnArray)) return returnArray;

      const matchMode = getXMatchMode(args[4], ctx, evaluate);
      if (isError(matchMode)) return matchMode;

      const searchMode = getSearchMode(args[5], ctx, evaluate);
      if (isError(searchMode)) return searchMode;

      const lookupValue = (args[0] && args[0].type === "omitted")
        ? null
        : evaluate(args[0], ctx);
      const search = { kind: "xmatch", matchMode, searchMode } as const;
      // Rows past the lookup table's extent are blank; use them only when they cannot match.
      let lookupArray = source.table, blankRows = source.blankRows;
      if (blankRows && !canSkipBlankTail(lookupValue, search)) {
        const full = source.full();
        if (isError(full)) return full;
        lookupArray = full; blankRows = 0;
      }
      if (blankRows && lookupArray.width !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const lookupVector = blankRows
        ? { values: lookupArray.values.map((row) => row[0] ?? null), lookupAxis: "row" as const }
        : getLookupVectorInfo(lookupArray);
      if (isError(lookupVector)) return lookupVector;
      const lookupLength = lookupVector.values.length + blankRows;

      const matchIndex = resolveLookupIndex(lookupValue, lookupVector.values, search, ctx);
      if (isError(matchIndex)) {
        if (matchIndex.type === ErrorType.NA && args[3]) {
          return evaluate(args[3], ctx);
        }
        return matchIndex;
      }

      if (returnRange?.type === "range" && blankRows) return xlookupReturnRow(returnRange, lookupLength, matchIndex, ctx);
      const returnValues = returnArray ?? resolveArrayLikeResultOperand(args[2], ctx, evaluate);
      if (isError(returnValues)) return returnValues;
      return resolveXLookupReturnValue(
        returnValues,
        lookupVector.lookupAxis,
        lookupLength,
        matchIndex,
      );
    },
  },
];
