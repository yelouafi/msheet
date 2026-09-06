export interface WorkbookEditReadModel {
  readonly sheetId: string;
  readonly cell: {readonly row: number; readonly col: number};
  readonly input: string;
  readonly status: "editing" | "committing";
  readonly rejectionCode?: string;
}
