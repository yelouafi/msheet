import { useMemo } from "react";
import {
  createConditionalFormatSelectionModel,
  type ConditionalFormatSelectionModel,
} from "../store/conditional-format-selection-model";

export type ConditionalFormatSelectionStoreBridge = ConditionalFormatSelectionModel;

export function useConditionalFormatSelectionStoreBridge(
  rangeSeparator: string,
): ConditionalFormatSelectionStoreBridge {
  return useMemo(
    () => createConditionalFormatSelectionModel(rangeSeparator),
    [rangeSeparator],
  );
}
