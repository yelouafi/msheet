import type {WorkbookSession} from "./spreadsheet-ui-session";
import {getUiStrings, type UiMessageKey} from "./ui-messages";

export type WorkbookSheetFeedbackReadModel = NonNullable<ReturnType<WorkbookSession["snapshot"]>["sheetCommandFeedback"]>;
const labels = {
  added: "feedback.sheetAdded", copied: "feedback.sheetCopied", deleted: "feedback.sheetDeleted",
  hidden: "feedback.sheetHidden", moved: "feedback.sheetMoved", renamed: "feedback.sheetRenamed",
  "color-set": "feedback.sheetTabColorSet", "color-cleared": "feedback.sheetTabColorCleared", unhidden: "feedback.sheetUnhidden",
} as const satisfies Record<WorkbookSheetFeedbackReadModel["kind"], UiMessageKey>;

/** The one-line announcement of a committed sheet operation, shown as an information notice in the message area. */
export function getWorkbookSheetFeedbackText(feedback: WorkbookSheetFeedbackReadModel, t: ReturnType<typeof getUiStrings>["t"]): string {
  return t(labels[feedback.kind], {detail: feedback.name});
}
