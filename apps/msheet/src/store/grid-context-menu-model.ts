import { session } from "./spreadsheet-runtime";
import type {
  GridContextMenuKind,
  GridContextMenuModel,
} from "@msheet/session";

export function getGridContextMenuModel(kind: GridContextMenuKind): GridContextMenuModel {
  return session.getGridContextMenuModel(kind);
}
