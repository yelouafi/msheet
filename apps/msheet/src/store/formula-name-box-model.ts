import type {
  SpreadsheetNameBoxCommand,
  SpreadsheetNameBoxCommitResult,
} from "@msheet/session";
import { interaction, session } from "./spreadsheet-runtime";

export function getSelectionNameBoxLabel(): string {
  return session.getSelectionNameBoxLabel();
}

export function dispatchNameBoxCommand(
  command: SpreadsheetNameBoxCommand,
): SpreadsheetNameBoxCommitResult {
  const result = session.dispatchNameBoxCommand(command);
  if (result.ok && result.mode === "goTo") {
    interaction.focusGrid();
  }
  return result;
}

export function commitNameBoxValue(value: string): SpreadsheetNameBoxCommitResult {
  return dispatchNameBoxCommand({
    kind: "commitNameBoxValue",
    value,
  });
}
