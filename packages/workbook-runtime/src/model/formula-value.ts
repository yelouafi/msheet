import {ErrorType, SpreadsheetError} from "@msheet/core/errors";
import type {CellValue} from "@msheet/core/types";
import {storeValue} from "./value";

/** Formula-result boundary only. Document/storage validation continues to use
 * strict storeValue; malformed evaluator scalars become spreadsheet errors. */
export function storeFormulaScalarValue(value: CellValue) {
  try {return storeValue(value);}
  catch (error) {
    if (!(error instanceof TypeError)) throw error;
    return storeValue(new SpreadsheetError(ErrorType.VALUE));
  }
}
