import type {WorkbookStructuralChange} from "./structural-change";
import type {WorkbookDuplicateRemovalResult} from "../command-feedback";
/** Transient semantic commit metadata, never copied into a history restore. */
export interface WorkbookCommandEffects {
  readonly historyTransparent?: true;
  readonly structure: readonly WorkbookStructuralChange[];
  readonly duplicateRemovals?: readonly WorkbookDuplicateRemovalResult[];
}
