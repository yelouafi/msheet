import type { CellValue } from "@msheet/core/types";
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
  getLookupVectorInfo,
  getLookupVectorOperand,
  getScalarMatchMode,
  getXMatchMode,
  getScalarXMatchMode,
  getSearchMode,
  getScalarSearchMode,
  isApproximateLookupValue,
  liftLookupIndexResult,
  resolveLookupIndex,
  resolveXLookupReturnValue,
} from "@msheet/formula/lookup-runtime";

type LookupTableState = { table: ArrayLikeData; vector: CellValue[] };

export const LOOKUP_FUNCTIONS: FormulaFunctionDefinition[] = [
  {
    id: "match",
    canonicalName: "MATCH",
    category: "lookup",
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 3) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const vector = getLookupVectorOperand(args[1], ctx, evaluate);
      if (isError(vector)) return vector;

      const lookupValue = evaluate(args[0], ctx);
      const modeValue = (!args[2] || args[2].type === "omitted")
        ? ctx.numeric.fromNumber(1)
        : evaluate(args[2], ctx);
      return liftLookupIndexResult(
        [lookupValue, modeValue],
        vector,
        ctx,
        (([, modeCell], innerCtx) => {
          const mode = getScalarMatchMode(modeCell ?? null, innerCtx);
          if (isError(mode)) return mode;
          return { kind: "match", mode };
        }),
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

      const table = resolveArrayLikeOperand(args[1], ctx, evaluate);
      if (isError(table)) return table;

      return {
        collected: {
          table,
          vector: table.values.map((row) => row[0] ?? null),
        },
        liftedArgs: [args[0], args[2], ...(args[3] ? [args[3]] : [])],
      };
    },
    ({ table, vector }, [lookupValue, colIndexValue, approximateValue], ctx) => {
      const colIndex = colIndexValue as number;
      if (colIndex < 1) return new SpreadsheetError(ErrorType.VALUE);
      if (colIndex > table.width) return new SpreadsheetError(ErrorType.REF);

      const approximate = isApproximateLookupValue(approximateValue as CellValue, ctx);
      const matchIndex = resolveLookupIndex(
        lookupValue as CellValue,
        vector,
        { kind: "match", mode: approximate ? 1 : 0 },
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

      const approximate = isApproximateLookupValue(approximateValue as CellValue, ctx);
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

      const vector = getLookupVectorOperand(args[1], ctx, evaluate);
      if (isError(vector)) return vector;

      const lookupValue = evaluate(args[0], ctx);
      const matchModeValue = (!args[2] || args[2].type === "omitted")
        ? ctx.numeric.fromNumber(0)
        : evaluate(args[2], ctx);
      const searchModeValue = (!args[3] || args[3].type === "omitted")
        ? ctx.numeric.fromNumber(1)
        : evaluate(args[3], ctx);
      return liftLookupIndexResult(
        [lookupValue, matchModeValue, searchModeValue],
        vector,
        ctx,
        (([, matchModeCell, searchModeCell], innerCtx) => {
          const matchMode = getScalarXMatchMode(matchModeCell ?? null, innerCtx);
          if (isError(matchMode)) return matchMode;
          const searchMode = getScalarSearchMode(searchModeCell ?? null, innerCtx);
          if (isError(searchMode)) return searchMode;
          return { kind: "xmatch", matchMode, searchMode };
        }),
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

      const lookupArray = resolveArrayLikeOperand(args[1], ctx, evaluate);
      if (isError(lookupArray)) return lookupArray;
      const lookupVector = getLookupVectorInfo(lookupArray);
      if (isError(lookupVector)) return lookupVector;

      const returnArray = resolveArrayLikeResultOperand(args[2], ctx, evaluate);
      if (isError(returnArray)) return returnArray;

      const matchMode = getXMatchMode(args[4], ctx, evaluate);
      if (isError(matchMode)) return matchMode;

      const searchMode = getSearchMode(args[5], ctx, evaluate);
      if (isError(searchMode)) return searchMode;

      const lookupValue = (args[0] && args[0].type === "omitted")
        ? null
        : evaluate(args[0], ctx);
      const matchIndex = resolveLookupIndex(
        lookupValue,
        lookupVector.values,
        { kind: "xmatch", matchMode, searchMode },
        ctx,
      );
      if (isError(matchIndex)) {
        if (matchIndex.type === ErrorType.NA && args[3]) {
          return evaluate(args[3], ctx);
        }
        return matchIndex;
      }

      return resolveXLookupReturnValue(
        returnArray,
        lookupVector.lookupAxis,
        lookupVector.values.length,
        matchIndex,
      );
    },
  },
];
