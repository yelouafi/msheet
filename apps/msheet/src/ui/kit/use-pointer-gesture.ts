import {useEffect, useRef} from "react";

/**
 * DOM plumbing for one pointer drag (docs/ui-shell.md, "Behavior hooks"): pointer capture on the pressed element,
 * window listeners filtered to that pointer, and the rules every gesture shares. Gesture meaning (targets, previews,
 * commands) stays with the caller and its interaction controller.
 *
 * - `onEnd` runs once, on pointerup of the gesture's pointer; that is the only commit point. The gesture is already
 *   over when it runs, so the lostpointercapture that browsers fire after pointerup is ignored.
 * - Escape, pointercancel, lost capture before pointerup, window blur, `cancel()` and unmount run `onCancel` instead.
 * - Listeners use the capture phase, so object chrome that stops propagation does not hide the end of a gesture.
 */
export interface PointerGestureHandlers {
  onMove?(event: PointerEvent): void;
  onEnd(event: PointerEvent): void;
  onCancel(): void;
}

export interface PointerGestureOptions {
  /** Escape that cancels a gesture also stops propagating (the key means only "cancel the drag"). */
  stopEscapePropagation?: boolean;
}

/** The pointer-down event that starts a gesture. */
export interface PointerGestureStart {
  readonly pointerId: number;
  readonly currentTarget: EventTarget | null;
}

export interface PointerGesture {
  /**
   * Starts tracking `event`'s pointer, capturing it on `element` (default: the event's current target). Returns false
   * (and changes nothing) while another gesture is active.
   */
  begin(event: PointerGestureStart, element?: Element | null): boolean;
  /** Ends the active gesture without a commit; no-op when idle. */
  cancel(): void;
  /** The active gesture's pointer, or null. */
  pointerId(): number | null;
}

export function usePointerGesture(handlers: PointerGestureHandlers, options: PointerGestureOptions = {}): PointerGesture {
  const latest = useRef({handlers, options}); latest.current = {handlers, options};
  const gesture = useRef<PointerGesture | null>(null);
  if (!gesture.current) gesture.current = createPointerGesture(() => latest.current);
  useEffect(() => () => gesture.current!.cancel(), []);
  return gesture.current;
}

function createPointerGesture(current: () => {handlers: PointerGestureHandlers; options: PointerGestureOptions}): PointerGesture {
  let active: {pointerId: number; element: Element | null} | null = null;
  const own = (event: PointerEvent) => active !== null && event.pointerId === active.pointerId;
  const stop = () => {
    const ended = active; active = null;
    window.removeEventListener("pointermove", move, true); window.removeEventListener("pointerup", up, true);
    window.removeEventListener("pointercancel", lost, true); window.removeEventListener("lostpointercapture", lost, true);
    window.removeEventListener("keydown", key, true); window.removeEventListener("blur", cancel);
    if (ended?.element?.hasPointerCapture?.(ended.pointerId)) ended.element.releasePointerCapture(ended.pointerId);
    return ended !== null;
  };
  const cancel = () => {if (stop()) current().handlers.onCancel();};
  const move = (event: PointerEvent) => {if (own(event)) current().handlers.onMove?.(event);};
  const up = (event: PointerEvent) => {if (own(event) && stop()) current().handlers.onEnd(event);};
  const lost = (event: PointerEvent) => {if (own(event)) cancel();};
  const key = (event: KeyboardEvent) => {
    if (event.key !== "Escape" || !active) return;
    event.preventDefault();
    if (current().options.stopEscapePropagation) event.stopPropagation();
    cancel();
  };
  return {
    begin(event, element = event.currentTarget instanceof Element ? event.currentTarget : null) {
      if (active) return false;
      active = {pointerId: event.pointerId, element};
      window.addEventListener("pointermove", move, {capture: true, passive: false}); window.addEventListener("pointerup", up, true);
      window.addEventListener("pointercancel", lost, true); window.addEventListener("lostpointercapture", lost, true);
      window.addEventListener("keydown", key, true); window.addEventListener("blur", cancel);
      try {element?.setPointerCapture?.(event.pointerId);} catch {
        // Synthetic or already-released pointers cannot be captured; window listeners still end the gesture.
      }
      return true;
    },
    cancel,
    pointerId: () => active?.pointerId ?? null,
  };
}
