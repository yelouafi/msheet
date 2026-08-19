import { msheetFormatAdapter } from "@msheet/msheet-format";
import { workbookXlsxAdapter } from "@msheet/workbook-xlsx";

/** App-host composition point for external workbook formats. */
export const workbookFormatAdapters = {
  msheet: msheetFormatAdapter,
  xlsx: workbookXlsxAdapter,
} as const;

export type WorkbookFormatId = keyof typeof workbookFormatAdapters;
