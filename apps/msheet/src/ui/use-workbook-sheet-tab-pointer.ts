import {useEffect, useRef, useState, type PointerEvent as ReactPointerEvent, type RefObject} from "react";
import {WorkbookSheetTabPointerController, type WorkbookSheetTabDrag, type WorkbookInteractionResult} from "@msheet/interaction";
import {getWorkbookSheetTabsReadModel, type WorkbookSession} from "./spreadsheet-ui-session";

/** DOM measurements/capture for the headless sheet-tab gesture controller. */
export function useWorkbookSheetTabPointer(session: WorkbookSession, tabs: RefObject<HTMLDivElement | null>,
  onOutcome: (result: WorkbookInteractionResult) => void, onError: (error: unknown) => void) {
  const [preview, setPreview] = useState<WorkbookSheetTabDrag | null>(null);
  const pointer = useRef(new WorkbookSheetTabPointerController());
  const capture = useRef<{element: HTMLButtonElement; pointerId: number} | null>(null), busy = useRef(false);
  const suppressed = useRef<{sheetId: string; until: number} | null>(null);
  const callbacks = useRef({onOutcome, onError}); callbacks.current = {onOutcome, onError};
  useEffect(() => {
    let mounted = true;
    const controller = pointer.current;
    const release = () => {
      const id = capture.current?.pointerId, element = capture.current?.element;
      capture.current = null; controller.cancel();
      if (id !== undefined && element?.hasPointerCapture?.(id)) element.releasePointerCapture(id);
      if (mounted) setPreview(null);
    };
    const suppress = () => {
      const sheetId = capture.current?.element.dataset.sheetId;
      if (sheetId) suppressed.current = {sheetId, until: Date.now() + 500};
    };
    const cancel = () => {if (controller.dragging) suppress(); release();};
    const targets = () => {
      const elements = new Map(Array.from(tabs.current?.querySelectorAll<HTMLButtonElement>('[role="tab"]') ?? [], element => [element.dataset.sheetId!, element]));
      return getWorkbookSheetTabsReadModel(session.snapshot()).sheetTabs.map(sheet => {
        const rect = elements.get(sheet.id)?.getBoundingClientRect();
        return {sheetId: sheet.id, midpoint: rect ? rect.left + rect.width / 2 : Number.NaN};
      });
    };
    const input = (event: PointerEvent) => ({pointerId: event.pointerId, x: event.clientX, y: event.clientY});
    const enabled = () => !busy.current && !session.snapshot().editing;
    const move = (event: PointerEvent) => {
      if (event.pointerId !== controller.pointerId) return;
      const next = controller.move(input(event), targets(), enabled());
      if (next) event.preventDefault();
      setPreview(next);
      if (controller.pointerId === null) release();
    };
    const up = (event: PointerEvent) => {
      if (event.pointerId !== controller.pointerId) return;
      controller.move(input(event), targets(), enabled());
      if (controller.dragging) {event.preventDefault(); suppress();}
      const command = controller.finish(input(event), targets(), enabled());
      // finish clears headless state; release capture with the event's pointer id.
      const element = capture.current?.element;
      if (element?.hasPointerCapture?.(event.pointerId)) element.releasePointerCapture(event.pointerId);
      release();
      if (!command) return;
      busy.current = true;
      void session.execute(command).then(result => {if (mounted) callbacks.current.onOutcome(result);})
        .catch(error => {if (mounted) callbacks.current.onError(error);}).finally(() => {busy.current = false;});
    };
    const pointerCancel = (event: PointerEvent) => {if (event.pointerId === controller.pointerId) cancel();};
    const key = (event: KeyboardEvent) => {if (event.key === "Escape" && controller.pointerId !== null) {event.preventDefault(); cancel();}};
    // Session changes can invalidate a gesture before the next pointer event.
    const unsubscribe = session.subscribe(() => {
      if (controller.pointerId === null) return;
      const dragging = controller.dragging;
      if (!controller.reconcile(getWorkbookSheetTabsReadModel(session.snapshot()).sheetTabs.map(sheet => sheet.id), enabled())) {
        if (dragging) suppress();
        release();
      }
    });
    window.addEventListener("pointermove", move, {capture: true, passive: false});
    window.addEventListener("pointerup", up, true); window.addEventListener("pointercancel", pointerCancel, true);
    window.addEventListener("lostpointercapture", pointerCancel, true);
    window.addEventListener("keydown", key, true); window.addEventListener("blur", cancel);
    return () => {
      mounted = false; unsubscribe(); release();
      window.removeEventListener("pointermove", move, true); window.removeEventListener("pointerup", up, true);
      window.removeEventListener("pointercancel", pointerCancel, true); window.removeEventListener("keydown", key, true);
      window.removeEventListener("blur", cancel); window.removeEventListener("lostpointercapture", pointerCancel, true);
    };
  }, [session, tabs]);
  return {preview,
    begin: (event: ReactPointerEvent<HTMLButtonElement>, sheetId: string) => {
      if (event.button !== 0 || event.isPrimary === false) return;
      suppressed.current = null;
      const snapshot = session.snapshot();
      if (!pointer.current.begin({pointerId: event.pointerId, x: event.clientX, y: event.clientY}, sheetId,
        getWorkbookSheetTabsReadModel(snapshot).sheetTabs.map(sheet => sheet.id), !busy.current && !snapshot.editing)) return;
      capture.current = {element: event.currentTarget, pointerId: event.pointerId};
      try {event.currentTarget.setPointerCapture?.(event.pointerId);} catch {
        // Window listeners still handle movement and cancellation when the
        // browser cannot capture this pointer (including synthetic input).
      }
    },
    suppressClick: (sheetId: string, detail: number) => {
      const value = suppressed.current; suppressed.current = null;
      return detail > 0 && value?.sheetId === sheetId && Date.now() < value.until;
    },
  };
}
