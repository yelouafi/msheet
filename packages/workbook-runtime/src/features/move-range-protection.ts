import type {CalculationBudget} from "../model/calculation-limits";
import type {CommandRejection} from "../command-rejection";
import {checkCopyRangeProtection, type RangeReplacementProtectionInput} from "./copy-range-protection";

/** Both authored replacement footprints require permission against their original
 * state. Automatic reference rewrites outside them do not become manual edits.
 * Same-sheet overlap callers pass the same before/after stores to both inputs. */
export function checkMoveRangeProtection(source: RangeReplacementProtectionInput, destination: RangeReplacementProtectionInput,
  budget: CalculationBudget): CommandRejection | undefined {
  for (const [input, side] of [[source, "source"], [destination, "destination"]] as const) {
    const denied = checkCopyRangeProtection(input, budget);
    if (denied) return {...denied, message: `Worksheet protection does not permit replacing the move ${side}.`};
  }
  return undefined;
}
