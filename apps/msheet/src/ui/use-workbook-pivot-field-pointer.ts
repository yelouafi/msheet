import {useEffect, useMemo, useRef, useState, type PointerEvent as ReactPointerEvent} from "react";
import {WorkbookPivotFieldPointerController, type WorkbookPivotFieldDropTarget} from "@msheet/interaction";
import {getWorkbookPivotFieldDragReadModel, type WorkbookPivotFieldDragSource, type WorkbookPivotEditorCommand, type WorkbookSession} from "./spreadsheet-ui-session";

/** Pointer capture and inspector DOM measurement; commands come from session. */
export function useWorkbookPivotFieldPointer(session: WorkbookSession, pivotId: string, enabled: boolean,
  onCommand: (command: WorkbookPivotEditorCommand) => unknown) {
  const panel = useRef<HTMLElement>(null);
  const owner = useMemo(() => ({session, pivotId, controller: new WorkbookPivotFieldPointerController()}), [session, pivotId]);
  const current = useRef({enabled, onCommand}); current.current = {enabled, onCommand};
  const gesture = useRef<{owner: typeof owner; model: NonNullable<ReturnType<typeof getWorkbookPivotFieldDragReadModel>>; trigger: HTMLElement; pointerId: number} | null>(null);
  const [preview, setPreview] = useState<{owner: typeof owner; id: string} | null>(null);
  const cancelGesture = useRef<() => void>(() => {});
  useEffect(() => {
    let scrollFrame = 0, lastPointer: PointerEvent | null = null;
    const clear = () => {
      const active = gesture.current;
      if (active?.owner !== owner) return;
      const pointerId = active.pointerId;
      cancelAnimationFrame(scrollFrame); scrollFrame = 0; lastPointer = null;
      gesture.current = null; owner.controller.cancel(); setPreview(null);
      if (pointerId !== null && active.trigger.hasPointerCapture?.(pointerId)) active.trigger.releasePointerCapture(pointerId);
    };
    cancelGesture.current = clear;
    const targets = (): WorkbookPivotFieldDropTarget[] => {
      const active = gesture.current, root = panel.current;
      if (active?.owner !== owner || !root) return [];
      const clip = root.querySelector("fieldset")!.getBoundingClientRect();
      return active.model.areas.flatMap(area => {
        const element = root.querySelector<HTMLElement>(`[data-pivot-drop-area="${area.area}"]`);
        if (!element) return [];
        const rect = element.getBoundingClientRect();
        const midpoints = Array.from(element.querySelectorAll<HTMLElement>("[data-pivot-drop-item]"), item => {
          const rect = item.getBoundingClientRect(); return (rect.top + rect.bottom) / 2;
        });
        return area.slots.map(slot => ({id: `${area.area}:${slot.beforeIndex}`, command: slot.command,
          left: Math.max(rect.left, clip.left), right: Math.min(rect.right, clip.right),
          top: Math.max(midpoints[slot.beforeIndex - 1] ?? rect.top, clip.top),
          bottom: Math.min(midpoints[slot.beforeIndex] ?? rect.bottom, clip.bottom)}));
      });
    };
    const move = (event: PointerEvent) => {
      if (gesture.current?.owner !== owner || event.pointerId !== owner.controller.pointerId) return;
      const target = owner.controller.move({pointerId: event.pointerId, x: event.clientX, y: event.clientY}, targets(), session.snapshot().workbook.revision, current.current.enabled);
      lastPointer = event;
      setPreview(previous => target ? previous?.owner === owner && previous.id === target.id ? previous : {owner, id: target.id} : null);
      if (owner.controller.pointerId === null) clear();
      else if (owner.controller.dragging) {event.preventDefault(); if (!scrollFrame) scrollFrame = requestAnimationFrame(scroll);}
    };
    const scroll = () => {
      scrollFrame = 0;
      const element = panel.current?.querySelector("fieldset"), event = lastPointer;
      if (!element || !event || gesture.current?.owner !== owner || !owner.controller.dragging) return;
      const rect = element.getBoundingClientRect();
      const delta = event.clientX >= rect.left && event.clientX < rect.right && event.clientY >= rect.top && event.clientY < rect.bottom
        ? event.clientY < rect.top + 40 ? -12 : event.clientY > rect.bottom - 40 ? 12 : 0 : 0;
      const before = element.scrollTop;
      element.scrollTop += delta;
      if (element.scrollTop !== before) move(event);
      if (!scrollFrame) scrollFrame = requestAnimationFrame(scroll);
    };
    const up = (event: PointerEvent) => {
      if (gesture.current?.owner !== owner || event.pointerId !== owner.controller.pointerId) return;
      const command = owner.controller.finish({pointerId: event.pointerId, x: event.clientX, y: event.clientY}, targets(), session.snapshot().workbook.revision, current.current.enabled);
      clear(); if (command) {event.preventDefault(); void current.current.onCommand(command);}
    };
    const cancel = (event: PointerEvent) => {if (event.pointerId === owner.controller.pointerId) clear();};
    const key = (event: KeyboardEvent) => {if (event.key === "Escape" && gesture.current?.owner === owner) {event.preventDefault(); event.stopPropagation(); clear();}};
    const unsubscribe = session.subscribe(() => {
      if (gesture.current?.owner === owner && !owner.controller.reconcile(session.snapshot().workbook.revision, current.current.enabled)) clear();
    });
    window.addEventListener("pointermove", move, {passive: false}); window.addEventListener("pointerup", up);
    window.addEventListener("pointercancel", cancel); window.addEventListener("lostpointercapture", cancel);
    window.addEventListener("keydown", key, true); window.addEventListener("blur", clear);
    return () => {
      clear(); unsubscribe(); window.removeEventListener("pointermove", move); window.removeEventListener("pointerup", up);
      window.removeEventListener("pointercancel", cancel); window.removeEventListener("lostpointercapture", cancel);
      window.removeEventListener("keydown", key, true); window.removeEventListener("blur", clear);
    };
  }, [owner, session]);
  useEffect(() => {if (!enabled) cancelGesture.current();}, [enabled, owner]);
  return {panel, dropTarget: preview?.owner === owner ? preview.id : null,
    begin(event: ReactPointerEvent<HTMLElement>, source: WorkbookPivotFieldDragSource) {
      if (event.button !== 0 || event.isPrimary === false || !current.current.enabled) return;
      const model = getWorkbookPivotFieldDragReadModel(session.snapshot(), pivotId, source);
      if (!model || !owner.controller.begin({pointerId: event.pointerId, x: event.clientX, y: event.clientY}, model.expectedRevision, true)) return;
      gesture.current = {owner, model, trigger: event.currentTarget, pointerId: event.pointerId};
      event.preventDefault(); event.currentTarget.focus();
      try {event.currentTarget.setPointerCapture(event.pointerId);} catch { /* Synthetic pointer input has no browser capture. */ }
    }};
}
