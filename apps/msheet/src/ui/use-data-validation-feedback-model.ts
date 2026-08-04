import { useCallback } from "react";
import { useFocusedExternalModel } from "./use-focused-external-model";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";

export function useDataValidationFeedbackModel() {
  const feedback = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    () => getSpreadsheetSessionRuntimeBinding().session.dataValidation.getFeedbackReadModel(),
  );
  const clearFeedback = useCallback(() => {
    getSpreadsheetSessionRuntimeBinding().session.dataValidation.clearFeedback();
  }, []);

  return { feedback, clearFeedback };
}
