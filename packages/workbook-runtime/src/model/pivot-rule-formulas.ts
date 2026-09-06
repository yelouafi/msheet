import type { ConditionalFormatPivotScope } from "@msheet/core/types";
import type { Immutable } from "../internal/owned-data";
import type { PivotFormulaProgram } from "./pivot-formula-program";

/** Scope identity survives an empty result and report movement. Operand labels
 * stay with the condition while each program retains its historical basis. */
export interface PivotRuleFormulas {
  readonly scope: Immutable<ConditionalFormatPivotScope>;
  readonly slots: readonly {
    readonly formula: string;
    readonly program: Immutable<PivotFormulaProgram>;
  }[];
}
