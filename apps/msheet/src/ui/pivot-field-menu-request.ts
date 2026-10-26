import {useSyncExternalStore} from "react";
import type {WorkbookSession} from "./spreadsheet-ui-session";

/**
 * The field list's link to the grid field menu (docs/ui-shell.md: filters are edited in one place, the grid). The panel
 * selects the menu's cell, then asks the grid overlays for the menu of a row/column field (`menuFieldId`) or a report
 * filter (`filterId`); the overlay that draws its button opens it. A request no overlay honors within a second lapses,
 * and the requester's `onLapse` reports it.
 */
export type PivotFieldMenuRequest = {readonly session: WorkbookSession; readonly pivotId: string; readonly menuFieldId: string | null; readonly filterId: string | null};
let current: PivotFieldMenuRequest | null = null;
const listeners = new Set<() => void>();
const publish = (next: PivotFieldMenuRequest | null) => {current = next; for (const listener of listeners) listener();};
const subscribe = (listener: () => void) => {listeners.add(listener); return () => {listeners.delete(listener);};};

export function requestPivotFieldMenu(request: PivotFieldMenuRequest, onLapse?: () => void) {
  publish(request);
  setTimeout(() => {if (current === request) {publish(null); onLapse?.();}}, 1000);
}
/** The overlay that opens the menu consumes the request. */
export function takePivotFieldMenuRequest(request: PivotFieldMenuRequest) {
  if (current === request) publish(null);
}
export function usePivotFieldMenuRequest(session: WorkbookSession) {
  const request = useSyncExternalStore(subscribe, () => current);
  return request?.session === session ? request : null;
}
