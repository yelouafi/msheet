import { useSyncExternalStore } from "react";
import {
  getWorkbookIdentity,
  setWorkbookDisplayName,
  subscribeWorkbookIdentity,
} from "../workbook-identity";

export function useWorkbookIdentity() {
  return useSyncExternalStore(
    subscribeWorkbookIdentity,
    getWorkbookIdentity,
    getWorkbookIdentity,
  );
}

export function useSetWorkbookDisplayName() {
  return setWorkbookDisplayName;
}
