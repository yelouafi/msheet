import type { ASTNode } from "../ast";
import type { CellValue } from "../../core/types";
import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { collectNumbers, sumNumbers } from "./shared";
import { isNumericValue } from "../../numeric";

function countReferencedValue(value: CellValue): number | SpreadsheetError {
  if (isError(value)) return value;
  return typeof value === "number" || isNumericValue(value) ? 1 : 0;
}

function countArgumentValue(
  arg: ASTNode,
  value: CellValue,
  ctx: Parameters<NonNullable<FormulaFunctionDefinition["impl"]>>[1],
): number | SpreadsheetError {
  if (isError(value)) return value;
  if (arg.type === "number" || arg.type === "boolean") return 1;
  if (arg.type === "string") {
    return ctx.numeric.parseText(arg.value) !== null ? 1 : 0;
  }
  return typeof value === "number" || isNumericValue(value) ? 1 : 0;
}

function visitArgumentValues(
  args: ASTNode[],
  ctx: Parameters<NonNullable<FormulaFunctionDefinition["impl"]>>[1],
  evaluate: (node: ASTNode, ctx: Parameters<NonNullable<FormulaFunctionDefinition["impl"]>>[1]) => CellValue,
  visit: (arg: ASTNode, value: CellValue) => SpreadsheetError | void,
): SpreadsheetError | null {
  for (const arg of args) {
    if (arg.type === "range") {
      const values = ctx.getRangeValues(
        arg.start.sheet ?? ctx.currentSheet,
        Math.min(arg.start.row, arg.end.row),
        Math.min(arg.start.col, arg.end.col),
        Math.max(arg.start.row, arg.end.row),
        Math.max(arg.start.col, arg.end.col),
      );
      for (const row of values) {
        for (const value of row) {
          const error = visit(arg, value);
          if (error) return error;
        }
      }
      continue;
    }

    const value = evaluate(arg, ctx);
    const error = visit(arg, value);
    if (error) return error;
  }

  return null;
}

export const AGGREGATE_FUNCTIONS: FormulaFunctionDefinition[] = [
  {
    id: "sum",
    canonicalName: "SUM",
    category: "math",
    localizedNames: {
      en: ["SUM"],
      fr: ["SOMME"],
    },
    impl: (args, ctx, evaluate) => {
      const nums = collectNumbers(args, ctx, evaluate);
      if (isError(nums)) return nums;
      return sumNumbers(nums, ctx);
    },
  },
  {
    id: "average",
    canonicalName: "AVERAGE",
    category: "statistical",
    aliases: ["AVG"],
    localizedNames: {
      en: ["AVERAGE"],
      fr: ["MOYENNE"],
    },
    impl: (args, ctx, evaluate) => {
      const nums = collectNumbers(args, ctx, evaluate);
      if (isError(nums)) return nums;
      if (nums.length === 0) return new SpreadsheetError(ErrorType.DIV0);
      return ctx.numeric.div(
        sumNumbers(nums, ctx),
        ctx.numeric.fromNumber(nums.length),
      );
    },
  },
  {
    id: "min",
    canonicalName: "MIN",
    category: "statistical",
    localizedNames: {
      en: ["MIN"],
      fr: ["MIN"],
    },
    impl: (args, ctx, evaluate) => {
      const nums = collectNumbers(args, ctx, evaluate);
      if (isError(nums)) return nums;
      if (nums.length === 0) return ctx.numeric.fromNumber(0);
      return nums.reduce((smallest, current) =>
        ctx.numeric.compare(current, smallest) < 0 ? current : smallest,
      );
    },
  },
  {
    id: "max",
    canonicalName: "MAX",
    category: "statistical",
    localizedNames: {
      en: ["MAX"],
      fr: ["MAX"],
    },
    impl: (args, ctx, evaluate) => {
      const nums = collectNumbers(args, ctx, evaluate);
      if (isError(nums)) return nums;
      if (nums.length === 0) return ctx.numeric.fromNumber(0);
      return nums.reduce((largest, current) =>
        ctx.numeric.compare(current, largest) > 0 ? current : largest,
      );
    },
  },
  {
    id: "count",
    canonicalName: "COUNT",
    category: "statistical",
    localizedNames: {
      en: ["COUNT"],
      fr: ["NB"],
    },
    impl: (args, ctx, evaluate) => {
      let count = 0;
      for (const arg of args) {
        if (arg.type === "range") {
          const values = ctx.getRangeValues(
            arg.start.sheet ?? ctx.currentSheet,
            Math.min(arg.start.row, arg.end.row),
            Math.min(arg.start.col, arg.end.col),
            Math.max(arg.start.row, arg.end.row),
            Math.max(arg.start.col, arg.end.col),
          );
          for (const row of values) {
            for (const value of row) {
              const nextCount = countReferencedValue(value);
              if (isError(nextCount)) return nextCount;
              count += nextCount;
            }
          }
          continue;
        }

        const value = evaluate(arg, ctx);
        const nextCount = arg.type === "cellRef"
          ? countReferencedValue(value)
          : countArgumentValue(arg, value, ctx);
        if (isError(nextCount)) return nextCount;
        count += nextCount;
      }
      return ctx.numeric.fromNumber(count);
    },
  },
  {
    id: "counta",
    canonicalName: "COUNTA",
    category: "statistical",
    localizedNames: {
      en: ["COUNTA"],
      fr: ["NBVAL"],
    },
    impl: (args, ctx, evaluate) => {
      let count = 0;
      const error = visitArgumentValues(args, ctx, evaluate, (_arg, value) => {
        if (value !== null) count += 1;
      });
      if (error) return error;
      return ctx.numeric.fromNumber(count);
    },
  },
  {
    id: "countblank",
    canonicalName: "COUNTBLANK",
    category: "statistical",
    localizedNames: {
      en: ["COUNTBLANK"],
      fr: ["NB.VIDE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      let count = 0;
      const error = visitArgumentValues(args, ctx, evaluate, (_arg, value) => {
        if (value === null || value === "") count += 1;
      });
      if (error) return error;
      return ctx.numeric.fromNumber(count);
    },
  },
  {
    id: "product",
    canonicalName: "PRODUCT",
    category: "math",
    localizedNames: {
      en: ["PRODUCT"],
      fr: ["PRODUIT"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length === 0) return new SpreadsheetError(ErrorType.VALUE);
      const nums = collectNumbers(args, ctx, evaluate);
      if (isError(nums)) return nums;
      let product = ctx.numeric.fromNumber(1);
      for (const value of nums) {
        product = ctx.numeric.mul(product, value);
      }
      return product;
    },
  },
];
