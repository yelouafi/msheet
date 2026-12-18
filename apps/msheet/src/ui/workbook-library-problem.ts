import {WorkbookLibraryConflict} from "../browser-persistence/workbook-library";
import {WorkbookLibrarySaveError} from "../browser-persistence/workbook-library-host";
import {workbookOpenErrorMessage} from "../workbook-open-error";
import type {getUiStrings} from "./ui-messages";

/**
 * The message for a failed workbook library operation (open, rename, duplicate, Make a copy): a change in another tab,
 * a failed save of the current workbook, else the workbook's open error.
 */
export function workbookLibraryProblem(failure: unknown, t: ReturnType<typeof getUiStrings>["t"]): string {
  return failure instanceof WorkbookLibraryConflict ? t("library.conflict")
    : failure instanceof WorkbookLibrarySaveError ? t("library.saveFailed") : workbookOpenErrorMessage(failure, t, "feedback.operationFailed");
}
