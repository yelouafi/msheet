import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { collectNumbers, sumNumbers } from "./shared";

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
      const nums = collectNumbers(args, ctx, evaluate);
      if (isError(nums)) return nums;
      return ctx.numeric.fromNumber(nums.length);
    },
  },
];
