export enum ErrorType {
  REF = "#REF!",
  DIV0 = "#DIV/0!",
  NUM = "#NUM!",
  VALUE = "#VALUE!",
  CALC = "#CALC!",
  SPILL = "#SPILL!",
  NA = "#N/A",
  NAME = "#NAME?",
  CYCLE = "#CYCLE!",
  NULL = "#NULL!",
}

export class SpreadsheetError {
  constructor(
    public type: ErrorType,
    public message?: string,
  ) {}

  toString(): string {
    return this.type;
  }
}

export function isError(value: unknown): value is SpreadsheetError {
  return value instanceof SpreadsheetError;
}
