export type SpreadsheetPasteSpecialMode =
  | "values"
  | "formats"
  | "formula"
  | "validation"
  | "column-width";

export type SpreadsheetPasteSpecialOperation =
  | "none"
  | "add"
  | "subtract"
  | "multiply"
  | "divide";

export interface SpreadsheetPasteSpecialOptions {
  mode: SpreadsheetPasteSpecialMode;
  operation: SpreadsheetPasteSpecialOperation;
  skipBlanks: boolean;
  transpose: boolean;
}

export const DEFAULT_SPREADSHEET_PASTE_SPECIAL_OPTIONS: SpreadsheetPasteSpecialOptions = {
  mode: "values",
  operation: "none",
  skipBlanks: false,
  transpose: false,
};

export function normalizeSpreadsheetPasteSpecialOptions(
  input: SpreadsheetPasteSpecialMode | SpreadsheetPasteSpecialOptions,
): SpreadsheetPasteSpecialOptions {
  const options = typeof input === "string"
    ? { ...DEFAULT_SPREADSHEET_PASTE_SPECIAL_OPTIONS, mode: input }
    : { ...input };
  if (options.mode === "formats" || options.mode === "validation" || options.mode === "column-width") {
    options.operation = "none";
  }
  if (options.mode === "column-width") {
    options.skipBlanks = false;
    options.transpose = false;
  }
  return options;
}

