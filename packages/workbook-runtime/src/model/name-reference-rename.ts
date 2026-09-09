import type {NamedRangeScope} from "@msheet/core/types";

/** Namespace facts at the edit, independent of later sheet/name mutations. */
export interface NameReferenceRename {
  readonly kind: "renameName";
  readonly oldName: string;
  readonly newName: string;
  readonly scope: NamedRangeScope;
  readonly workbookName: string | null;
  /** Omitted in histories authored before scope-capture preservation. */
  readonly destination?: {
    readonly hasWorkbookName: boolean;
    readonly localSheetIds: readonly string[];
  };
  readonly sheets: readonly {
    readonly id: string;
    readonly name: string;
    readonly hasLocalName: boolean;
  }[];
}
