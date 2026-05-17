import { session } from "./spreadsheet-runtime";

export function getSelectionNameBoxLabel(): string {
  return session.getSelectionNameBoxLabel();
}
