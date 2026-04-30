import {
  SpreadsheetEngine as WorkbookSpreadsheetEngine,
  type EngineOptions,
} from "@msheet/workbook/SpreadsheetEngine";
import { STANDARD_CONDITIONAL_FORMAT_SERVICE } from "@msheet/conditional-formatting";

export type {
  BorderEdgePatch,
  CellFormatPatch,
  DocumentMutationOptions,
  EngineOptions,
  Listener,
  NamedRangeInput,
  PersistenceAdapter,
  PersistedState,
} from "@msheet/workbook/SpreadsheetEngine";

export class SpreadsheetEngine extends WorkbookSpreadsheetEngine {
  constructor(options: EngineOptions = {}) {
    super({
      ...options,
      conditionalFormatService:
        options.conditionalFormatService ?? STANDARD_CONDITIONAL_FORMAT_SERVICE,
    });
  }
}
