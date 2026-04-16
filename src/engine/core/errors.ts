export enum ErrorType {
  REF = "#REF!",
  DIV0 = "#DIV/0!",
  VALUE = "#VALUE!",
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
