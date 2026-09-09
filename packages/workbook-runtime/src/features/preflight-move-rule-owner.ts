import type {RangeMoveRuleOwner} from "../command-rejection";
import {moveRuleFormulaBindings} from "./move-rule-formula-bindings";

export class RangeMoveRuleError extends TypeError {
  readonly owner: RangeMoveRuleOwner;
  constructor(message: string, owner: RangeMoveRuleOwner) {
    super(message); this.owner = Object.freeze({...owner});
  }
}

/** Check the complete original logical owner before clipping overwritten cells.
 * Replay retained programs so earlier edits and reference hosts keep their
 * meaning. Only wholly removed owners are exempt from this preflight. */
export function preflightMoveRuleOwner(owner: RangeMoveRuleOwner,
  ...args: Parameters<typeof moveRuleFormulaBindings>) {
  try {moveRuleFormulaBindings(...args);}
  catch (error) {
    if (error instanceof TypeError) throw new RangeMoveRuleError(error.message, owner);
    throw error;
  }
}
