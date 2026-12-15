import {useEffect, useMemo, useRef, useState, type PointerEvent as ReactPointerEvent} from "react";
import {WorkbookPivotFieldPointerController, type WorkbookPivotFieldDropTarget} from "@msheet/interaction";
import {getWorkbookPivotFieldDragReadModel, type WorkbookPivotFieldDragSource, type WorkbookPivotEditorCommand, type WorkbookSession} from "./spreadsheet-ui-session";
import {usePointerGesture} from "./kit/use-pointer-gesture";

/** Inspector DOM measurement and auto-scroll; commands come from session, capture and cancellation from usePointerGesture. */
export function useWorkbookPivotFieldPointer(session: WorkbookSession, pivotId: string, enabled: boolean,
  onCommand: (command: WorkbookPivotEditorCommand) => unknown) {
  const panel = useRef<HTMLElement>(null);
  const owner = useMemo(() => ({session, pivotId, controller: new WorkbookPivotFieldPointerController()}), [session, pivotId]);
  const current = useRef({enabled, onCommand}); current.current = {enabled, onCommand};
  const gesture = useRef<{owner: typeof owner; model: NonNullable<ReturnType<typeof getWorkbookPivotFieldDragReadModel>>} | null>(null);
  const [preview, setPreview] = useState<{owner: typeof owner; id: string} | null>(null);
  const scroll = useRef({frame: 0, lastPointer: null as PointerEvent | null});
  const reset = () => {
    const active = gesture.current;
    cancelAnimationFrame(scroll.current.frame); scroll.current = {frame: 0, lastPointer: null};
    gesture.current = null; active?.owner.controller.cancel(); setPreview(null);
  };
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
    if (gesture.current?.owner !== owner) return;
    const target = owner.controller.move({pointerId: event.pointerId, x: event.clientX, y: event.clientY}, targets(), session.snapshot().workbook.revision, current.current.enabled);
    scroll.current.lastPointer = event;
    setPreview(previous => target ? previous?.owner === owner && previous.id === target.id ? previous : {owner, id: target.id} : null);
    if (owner.controller.pointerId === null) pointer.cancel();
    else if (owner.controller.dragging) {event.preventDefault(); if (!scroll.current.frame) scroll.current.frame = requestAnimationFrame(autoScroll);}
  };
  const autoScroll = () => {
    scroll.current.frame = 0;
    const element = panel.current?.querySelector("fieldset"), event = scroll.current.lastPointer;
    if (!element || !event || gesture.current?.owner !== owner || !owner.controller.dragging) return;
    const rect = element.getBoundingClientRect();
    const delta = event.clientX >= rect.left && event.clientX < rect.right && event.clientY >= rect.top && event.clientY < rect.bottom
      ? event.clientY < rect.top + 40 ? -12 : event.clientY > rect.bottom - 40 ? 12 : 0 : 0;
    const before = element.scrollTop;
    element.scrollTop += delta;
    if (element.scrollTop !== before) move(event);
    if (!scroll.current.frame && gesture.current?.owner === owner) scroll.current.frame = requestAnimationFrame(autoScroll);
  };
  const pointer = usePointerGesture({
    onMove: move,
    onEnd(event) {
      if (gesture.current?.owner !== owner) {reset(); return;}
      const command = owner.controller.finish({pointerId: event.pointerId, x: event.clientX, y: event.clientY}, targets(), session.snapshot().workbook.revision, current.current.enabled);
      reset(); if (command) {event.preventDefault(); void current.current.onCommand(command);}
    },
    onCancel: reset,
  }, {stopEscapePropagation: true});
  useEffect(() => {
    const unsubscribe = session.subscribe(() => {
      if (gesture.current?.owner === owner && !owner.controller.reconcile(session.snapshot().workbook.revision, current.current.enabled)) pointer.cancel();
    });
    return () => {unsubscribe(); pointer.cancel();};
  }, [owner, session, pointer]);
  useEffect(() => {if (!enabled) pointer.cancel();}, [enabled, owner, pointer]);
  return {panel, dropTarget: preview?.owner === owner ? preview.id : null,
    begin(event: ReactPointerEvent<HTMLElement>, source: WorkbookPivotFieldDragSource) {
      if (event.button !== 0 || event.isPrimary === false || !current.current.enabled) return;
      const model = getWorkbookPivotFieldDragReadModel(session.snapshot(), pivotId, source);
      if (!model || pointer.pointerId() !== null || !owner.controller.begin({pointerId: event.pointerId, x: event.clientX, y: event.clientY}, model.expectedRevision, true)) return;
      gesture.current = {owner, model};
      event.preventDefault(); event.currentTarget.focus();
      pointer.begin(event);
    }};
}
