import type {NamedRangeScope} from "@msheet/core/types";

export type NamedRangeErrorCode =
  | "duplicateName"
  | "commentTooLong"
  | "emptyName"
  | "emptyReference"
  | "generatedRange"
  | "invalidName"
  | "invalidReference"
  | "notFound"
  | "scopeChangeNotAllowed"
  | "tableNameConflict"
  | "unknownSheet";

export type NamedRangeCommand =
  | {
      kind: "createNamedRange";
      name: string;
      reference: string;
      scope: NamedRangeScope;
      comment?: string;
    }
  | {
      id: string;
      kind: "updateNamedRange";
      name: string;
      reference: string;
      scope: NamedRangeScope;
      comment?: string;
    }
  | {
      id: string;
      kind: "deleteNamedRange";
    }
  | {
      ids: string[];
      kind: "deleteNamedRanges";
    }
  | {
      id: string;
      kind: "navigateToNamedRange";
    }
  | {
      id: string;
      kind: "renameTableName";
      name: string;
    };

export interface NamedRangeItemReadModel {
  editable: boolean;
  definitionEditable: boolean;
  removable: boolean;
  kind: "definedName" | "tableName";
  managedBy?: "pivot" | "table";
  id: string;
  name: string;
  reference: string;
  scope: NamedRangeScope;
  scopeSheetName?: string;
  targetSheetId?: string;
  targetSheetName?: string;
  hasReferenceError: boolean;
  navigable: boolean;
  comment: string;
  value: string;
  hasError: boolean;
  valueUnavailable: boolean;
}


/** Which names the manager list shows. */
export type NamedRangeListFilter = "all" | "errors" | "noErrors" | "worksheet" | "workbook" | "defined" | "tables";
/** The manager list's sort column. */
export type NamedRangeListSort = "name" | "value" | "scope" | "reference" | "comment";
export interface NamedRangeListView {
  readonly filter?: NamedRangeListFilter;
  readonly sort?: NamedRangeListSort;
  readonly descending?: boolean;
}
