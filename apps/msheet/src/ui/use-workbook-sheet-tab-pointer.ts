import {useEffect, useRef, useState, type PointerEvent as ReactPointerEvent, type RefObject} from "react";
import {WorkbookSheetTabPointerController, type WorkbookSheetTabDrag, type WorkbookInteractionResult} from "@msheet/interaction";
import {getWorkbookSheetTabsReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import {usePointerGesture} from "./kit/use-pointer-gesture";

/** DOM measurements for the headless sheet-tab gesture controller; capture and cancellation come from usePointerGesture. */
export function useWorkbookSheetTabPointer(session: WorkbookSession, tabs: RefObject<HTMLDivElement | null>,
  onOutcome: (result: WorkbookInteractionResult) => void, onError: (error: unknown) => void) {
  const [preview, setPreview] = useState<WorkbookSheetTabDrag | null>(null);
  const controller = useRef(new WorkbookSheetTabPointerController()).current;
  const pressed = useRef<string | null>(null), busy = useRef(false), mounted = useRef(true);
  const suppressed = useRef<{sheetId: string; until: number} | null>(null);
  const callbacks = useRef({onOutcome, onError}); callbacks.current = {onOutcome, onError};
  const suppress = () => {if (pressed.current) suppressed.current = {sheetId: pressed.current, until: Date.now() + 500};};
  const reset = () => {pressed.current = null; controller.cancel(); if (mounted.current) setPreview(null);};
  const targets = () => {
    const elements = new Map(Array.from(tabs.current?.querySelectorAll<HTMLButtonElement>('[role="tab"]') ?? [], element => [element.dataset.sheetId!, element]));
    return getWorkbookSheetTabsReadModel(session.snapshot()).sheetTabs.map(sheet => {
      const rect = elements.get(sheet.id)?.getBoundingClientRect();
      return {sheetId: sheet.id, midpoint: rect ? rect.left + rect.width / 2 : Number.NaN};
    });
  };
  const input = (event: PointerEvent) => ({pointerId: event.pointerId, x: event.clientX, y: event.clientY});
  const enabled = () => !busy.current && !session.snapshot().editing;
  const gesture = usePointerGesture({
    onMove(event) {
      const next = controller.move(input(event), targets(), enabled());
      if (next) event.preventDefault();
      setPreview(next);
      if (controller.pointerId === null) gesture.cancel();
    },
    onEnd(event) {
      controller.move(input(event), targets(), enabled());
      if (controller.dragging) {event.preventDefault(); suppress();}
      const command = controller.finish(input(event), targets(), enabled());
      reset();
      if (!command) return;
      busy.current = true;
      void session.execute(command).then(result => {if (mounted.current) callbacks.current.onOutcome(result);})
        .catch(error => {if (mounted.current) callbacks.current.onError(error);}).finally(() => {busy.current = false;});
    },
    onCancel() {if (controller.dragging) suppress(); reset();},
  });
  useEffect(() => {
    mounted.current = true;
    // Session changes can invalidate a gesture before the next pointer event.
    const unsubscribe = session.subscribe(() => {
      if (controller.pointerId === null) return;
      // reconcile clears an invalid gesture, so read whether it was dragging first: its trailing click stays suppressed.
      const dragging = controller.dragging;
      if (controller.reconcile(getWorkbookSheetTabsReadModel(session.snapshot()).sheetTabs.map(sheet => sheet.id),
        !busy.current && !session.snapshot().editing)) return;
      if (dragging) suppress();
      gesture.cancel();
    });
    return () => {mounted.current = false; unsubscribe(); gesture.cancel();};
  }, [session, tabs, controller, gesture]);
  return {preview,
    begin: (event: ReactPointerEvent<HTMLButtonElement>, sheetId: string) => {
      if (event.button !== 0 || event.isPrimary === false) return;
      suppressed.current = null;
      const snapshot = session.snapshot();
      if (!controller.begin({pointerId: event.pointerId, x: event.clientX, y: event.clientY}, sheetId,
        getWorkbookSheetTabsReadModel(snapshot).sheetTabs.map(sheet => sheet.id), !busy.current && !snapshot.editing)) return;
      pressed.current = sheetId;
      if (!gesture.begin(event)) controller.cancel();
    },
    suppressClick: (sheetId: string, detail: number) => {
      const value = suppressed.current; suppressed.current = null;
      return detail > 0 && value?.sheetId === sheetId && Date.now() < value.until;
    },
  };
}
