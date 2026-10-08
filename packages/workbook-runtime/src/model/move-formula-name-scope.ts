export interface MoveFormulaNameScope {
  readonly sourceSheetId: string;
  readonly targetSheetId: string;
  readonly sourceSheetName: string;
  readonly targetSheetName: string;
  readonly sourceLocalNames: readonly string[];
  readonly unresolvedSourceNames: readonly string[];
  readonly shadowedWorkbookNames: readonly string[];
  readonly workbookQualifier: string | null;
}
