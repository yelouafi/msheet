import {WorkbookObjectPointerController, type WorkbookObjectResizeHandle} from "@msheet/interaction";
import {useEffect, useRef, useState, type KeyboardEvent as ReactKeyboardEvent, type PointerEvent as ReactPointerEvent,
  type ReactNode} from "react";
import {usePointerGesture} from "../kit/use-pointer-gesture";
import {useMountedRef} from "../use-mounted-ref";

interface Rect {readonly left: number; readonly top: number; readonly width: number; readonly height: number}
interface ResizeHandle {readonly handle: WorkbookObjectResizeHandle; readonly rect: Rect; readonly cursor: string}

/** What the frame reads from a renderer object view model (chart, image or slicer). */
export interface SheetObjectFrameObject {
  readonly id: string;
  readonly name: string;
  readonly rect: Rect;
  readonly handles: readonly ResizeHandle[];
  readonly zIndex: number;
  readonly selected: boolean;
  readonly interactive: boolean;
}

/** A renderer drag resolution: preview geometry and the anchor command that commits it. */
export interface SheetObjectDragResult<Command> {readonly rect: Rect; readonly handles: readonly ResizeHandle[]; readonly command: Command}

type DragDelta = NonNullable<ReturnType<WorkbookObjectPointerController["move"]>>;

/**
 * Selection, move and resize chrome shared by chart, image and slicer overlays (docs/ui-shell.md). Geometry and the
 * anchor command come from the renderer (`resolveDrag` over the frame captured at pointer-down); the gesture deltas
 * from the interaction controller; capture, Escape and lost-capture rules from `usePointerGesture`. One completed
 * gesture with a non-zero delta applies exactly one anchor command; a cancelled gesture applies none and drops the
 * preview.
 */
export function SheetObjectFrame<Frame extends {readonly sheetId: string}, Command>({object, frame, gestureKey, testId,
  resolveDrag, applyAnchor, editable, moveFrom, focusOnSelect, className, idleBorderClassName, selectObject, returnFocusToGrid, onKeyDown,
  ariaBusy, children}: {
  object: SheetObjectFrameObject;
  frame: Frame;
  /** Renderer layout key; a change cancels an in-flight gesture. */
  gestureKey: string;
  /** Prefix for the root and handle test ids (`${testId}-${id}`, `${testId}-resize-${id}-${handle}`). */
  testId: string;
  resolveDrag(frame: Frame, objectId: string, gesture: DragDelta): SheetObjectDragResult<Command> | null;
  applyAnchor(command: Command): Promise<void>;
  /** Whether the object can be moved and resized (it has an anchor command target). */
  editable: boolean;
  /** "frame": pressing anywhere on the object moves it; "handle": only where the child spreads `beginMove`. */
  moveFrom: "frame" | "handle";
  /** Focus the frame whenever the object becomes selected. */
  focusOnSelect: boolean;
  /** Kind-specific surface classes; the frame adds the selection border. */
  className: string;
  /** Border classes while the object is not selected. */
  idleBorderClassName: string;
  selectObject(objectId: string | null): void;
  returnFocusToGrid(): void;
  /** Kind-specific keys (Delete, Backspace). The frame owns Escape: cancel the gesture, deselect, return to grid. */
  onKeyDown?(event: ReactKeyboardEvent<HTMLDivElement>): void;
  ariaBusy?: boolean;
  children(frame: {beginMove(event: ReactPointerEvent): void}): ReactNode;
}) {
  const root = useRef<HTMLDivElement>(null), controller = useRef(new WorkbookObjectPointerController());
  const captured = useRef<Frame | null>(null), active = useMountedRef(), busy = useRef(false);
  const [preview, setPreview] = useState<SheetObjectDragResult<Command> | null>(null);
  const point = (event: PointerEvent) => ({pointerId: event.pointerId, x: event.clientX, y: event.clientY});
  const gesture = usePointerGesture({
    onMove(event) {
      const delta = controller.current.move(point(event));
      if (delta && captured.current) setPreview(resolveDrag(captured.current, object.id, delta));
    },
    onEnd(event) {
      const delta = controller.current.finish(point(event)), source = captured.current;
      controller.current.cancel(); captured.current = null; setPreview(null);
      if (!delta || !source || delta.deltaX === 0 && delta.deltaY === 0) return;
      const result = resolveDrag(source, object.id, delta); if (!result) return;
      busy.current = true;
      void (async () => {try {await applyAnchor(result.command);} finally {if (active.current) busy.current = false;}})();
    },
    onCancel() {controller.current.cancel(); captured.current = null; setPreview(null);},
  });
  useEffect(() => {gesture.cancel();}, [gesture, gestureKey, frame.sheetId]);
  useEffect(() => {if (!object.selected) gesture.cancel();}, [gesture, object.selected]);
  useEffect(() => {if (focusOnSelect && object.selected && object.interactive) root.current?.focus();}, [focusOnSelect, object.selected, object.interactive]);
  const begin = (event: ReactPointerEvent, handle: WorkbookObjectResizeHandle | null) => {
    event.stopPropagation();
    if (event.button !== 0 || !object.interactive) return;
    selectObject(object.id); root.current?.focus();
    if (!editable || busy.current) return;
    event.preventDefault();
    if (gesture.pointerId() !== null || !controller.current.begin({pointerId: event.pointerId, x: event.clientX, y: event.clientY, objectId: object.id, handle})) return;
    captured.current = frame; gesture.begin(event, root.current);
  };
  return <div ref={root} tabIndex={object.interactive ? 0 : -1} role="group" aria-label={object.name} aria-busy={ariaBusy}
      data-testid={`${testId}-${object.id}`} data-selected={object.selected || undefined}
      style={{...(preview?.rect ?? object.rect), position: "absolute", pointerEvents: object.interactive ? "auto" : "none", zIndex: object.zIndex}}
      className={`${className} ${object.selected ? "border-green-600 ring-1 ring-green-600" : idleBorderClassName}`}
      onPointerDown={event => {
        if (moveFrom === "frame") begin(event, null);
        else {event.stopPropagation(); if (object.interactive) selectObject(object.id);}
      }}
      onPointerUp={event => event.stopPropagation()}
      onFocus={() => {if (object.interactive) selectObject(object.id);}}
      onKeyDown={event => {
        event.stopPropagation();
        onKeyDown?.(event);
        if (event.key === "Escape") {gesture.cancel(); event.preventDefault(); selectObject(null); returnFocusToGrid();}
      }}>
      {children({beginMove: event => begin(event, null)})}
      {object.selected && object.interactive && editable ? (preview?.handles ?? object.handles).map(handle => <span key={handle.handle}
        data-testid={`${testId}-resize-${object.id}-${handle.handle}`} aria-hidden="true"
        className="absolute border border-green-700 bg-surface" style={{...handle.rect, cursor: handle.cursor}}
        onPointerDown={event => begin(event, handle.handle)} />) : null}
    </div>;
}
