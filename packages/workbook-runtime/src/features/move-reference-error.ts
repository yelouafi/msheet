import type {RangeMoveReferenceOwner} from "../command-rejection";
import {ownData} from "../internal/owned-data";

/** Preserve the logical reference owner when a projection cannot represent the
 * moved membership. No candidate or live workbook authority leaves the feature. */
export class RangeMoveReferenceError extends TypeError {
  readonly owner: RangeMoveReferenceOwner;
  constructor(message: string, owner: RangeMoveReferenceOwner) {
    super(message); this.owner = ownData(owner);
  }
}
