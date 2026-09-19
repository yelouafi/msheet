import type {WorkbookSnapshot} from "./create-workbook-snapshot";
import type {WorkbookCommand} from "./commands";
import type {WorkbookStructuralChange} from "./model/structural-change";
import type {Immutable} from "./internal/owned-data";
import type {DimensionWrite} from "./features/sheet-dimensions";

/** Durable automatic-height minima follow document round trips and history. */
export interface WorkbookAutomaticRowHeight {
  readonly sheetId: string;
  readonly row: number;
  readonly baseSize: number | null;
  readonly size: number;
}

export interface WorkbookResolvedRowHeights {
  readonly updates: readonly {readonly sheetId: string; readonly writes: readonly DimensionWrite[]}[];
  readonly automaticRows: readonly WorkbookAutomaticRowHeight[];
}

/** A trusted renderer/host service, outside the serializable command surface.
 * It can propose row dimensions only; the runtime validates and installs them
 * with the triggering edit in one publication and one history entry. */
export type WorkbookRowHeightResolver = (input: {
  readonly before: WorkbookSnapshot;
  readonly candidate: WorkbookSnapshot;
  readonly command: Immutable<WorkbookCommand> | null;
  readonly structure: readonly WorkbookStructuralChange[];
  /** Already rebased to candidate coordinates by the workbook runtime. */
  readonly automaticRows: readonly WorkbookAutomaticRowHeight[];
  readonly isCanceled: () => boolean;
}) => WorkbookResolvedRowHeights | Promise<WorkbookResolvedRowHeights>;
