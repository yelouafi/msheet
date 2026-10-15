import {ErrorType, SpreadsheetError} from "@msheet/core/errors";
import type {CellValue} from "@msheet/core/types";
import {storeValueFields} from "./value";
import {documentValueFromFields} from "./document-value";

/** Formula-result boundary only. Document/storage validation continues to use
 * strict storeValue; malformed evaluator scalars become spreadsheet errors. */
export function storeFormulaScalarValue(value: CellValue) {
  return documentValueFromFields(storeFormulaScalarFields(value));
}

export function storeFormulaScalarFields(value: CellValue) {
  try {return storeValueFields(value);}
  catch (error) {
    if (!(error instanceof TypeError)) throw error;
    return storeValueFields(new SpreadsheetError(ErrorType.VALUE));
  }
}
