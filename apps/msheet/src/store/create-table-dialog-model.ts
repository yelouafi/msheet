import { session } from "./spreadsheet-runtime";

export function getCreateTableRangeLabel(): string {
  return session.getCreateTableRangeLabel();
}
