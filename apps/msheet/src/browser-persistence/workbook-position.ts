import type {WorkbookSession} from "@msheet/session/runtime";
import type {WorkbookGridPositions} from "@msheet/renderer";

export type WorkbookPositionStorage = Pick<Storage, "getItem" | "setItem" | "removeItem">;
interface StoredPosition {version: 1; navigation?: unknown; positions?: unknown}
const maxCharacters = 262144;
export const workbookPositionKey = (id: string) => `msheet-working-position:${id}`;
function browserStorage(): WorkbookPositionStorage | undefined {try {return typeof localStorage === "undefined" ? undefined : localStorage;} catch {return undefined;}}
export function readWorkbookPosition(id: string, storage = browserStorage()): StoredPosition | undefined {
  try {
    const text = storage?.getItem(workbookPositionKey(id));
    if (!text || text.length > maxCharacters) return;
    const value = JSON.parse(text);
    if (value?.version === 1 && typeof value === "object" && !Array.isArray(value)) return value;
  } catch { /* Preferences cannot stop a valid workbook opening. */ }
}
export function removeWorkbookPosition(id: string, storage = browserStorage()) {
  try {storage?.removeItem(workbookPositionKey(id));} catch { /* Best effort local preference. */ }
}

/** One immutable identity/session binding. Preparing an inactive entry never
 * writes defaults; only adoption activates observation and renderer capture. */
export function createWorkbookPosition(id: string, session: WorkbookSession, saved: StoredPosition | undefined, storage = browserStorage()) {
  let active = false, disposed = false;
  let navigation = session.captureNavigation(), positions = saved?.positions;
  let capture: (() => WorkbookGridPositions | undefined) | undefined;
  let stop: (() => void) | undefined, timer: ReturnType<typeof setTimeout> | undefined;
  let written: string | undefined;
  const captureNavigation = () => {if (!session.snapshot().editing) navigation = session.captureNavigation();};
  const flush = () => {
    if (!active || disposed) return;
    if (timer !== undefined) {clearTimeout(timer); timer = undefined;}
    captureNavigation();
    const current = capture?.(); if (current !== undefined) positions = current;
    try {
      const text = JSON.stringify({version: 1, navigation, positions});
      if (text.length <= maxCharacters && text !== written) {storage?.setItem(workbookPositionKey(id), text); written = text;}
    } catch { /* Keep content saving/opening independent of local preferences. */ }
  };
  const changed = () => {
    if (!active || disposed || timer !== undefined) return;
    // Fixed window: continuous scrolling cannot postpone every write forever.
    timer = setTimeout(() => {timer = undefined; flush();}, 500);
  };
  return {
    initialPositions: saved?.positions,
    activate() {
      if (active || disposed) return;
      active = true;
      stop = session.subscribe(snapshot => {
        if (snapshot.editing) return;
        const previous = navigation; captureNavigation();
        if (previous.activeSheetId !== navigation.activeSheetId || previous.selections !== navigation.selections) changed();
      });
    },
    attachViewport(provider: () => WorkbookGridPositions | undefined) {
      if (disposed) return () => {};
      capture = provider;
      return () => {if (capture === provider) {flush(); capture = undefined;}};
    },
    viewportChanged: changed,
    flush,
    dispose() {if (disposed) return; flush(); disposed = true; stop?.(); capture = undefined;},
  };
}
export type WorkbookPositionBinding = ReturnType<typeof createWorkbookPosition>;
