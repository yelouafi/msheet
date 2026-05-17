import { session } from "./spreadsheet-runtime";

export function undo(): void {
  session.undo();
}

export function redo(): void {
  session.redo();
}
