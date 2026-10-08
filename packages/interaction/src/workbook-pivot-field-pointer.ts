import type {WorkbookPivotEditorCommand} from "@msheet/session";
export interface WorkbookPivotFieldPointer {readonly pointerId: number; readonly x: number; readonly y: number}
export interface WorkbookPivotFieldDropTarget {
  readonly id: string;
  readonly left: number; readonly top: number; readonly right: number; readonly bottom: number;
  readonly command: WorkbookPivotEditorCommand | null;
}

/** Host supplies measured inspector regions and session-authored commands. */
export class WorkbookPivotFieldPointerController {
  private gesture: {start: WorkbookPivotFieldPointer; revision: number; dragging: boolean} | null = null;
  get pointerId() {return this.gesture?.start.pointerId ?? null;}
  get dragging() {return this.gesture?.dragging ?? false;}
  cancel() {this.gesture = null;}
  begin(input: WorkbookPivotFieldPointer, revision: number, enabled: boolean) {
    if (this.gesture || !enabled || !Number.isFinite(input.x) || !Number.isFinite(input.y)) return false;
    this.gesture = {start: {...input}, revision, dragging: false}; return true;
  }
  reconcile(revision: number, enabled: boolean) {
    if (!this.gesture) return false;
    if (!enabled || revision !== this.gesture.revision) {this.cancel(); return false;}
    return true;
  }
  move(input: WorkbookPivotFieldPointer, targets: readonly WorkbookPivotFieldDropTarget[], revision: number, enabled: boolean) {
    const gesture = this.gesture;
    if (!gesture || input.pointerId !== gesture.start.pointerId) return null;
    if (!Number.isFinite(input.x) || !Number.isFinite(input.y) || !this.reconcile(revision, enabled)) {this.cancel(); return null;}
    if (!gesture.dragging && Math.hypot(input.x - gesture.start.x, input.y - gesture.start.y) < 6) return null;
    gesture.dragging = true;
    return targets.find(target => target.command && [target.left, target.top, target.right, target.bottom].every(Number.isFinite)
      && input.x >= target.left && input.x < target.right && input.y >= target.top && input.y < target.bottom) ?? null;
  }
  finish(input: WorkbookPivotFieldPointer, targets: readonly WorkbookPivotFieldDropTarget[], revision: number, enabled: boolean) {
    if (input.pointerId !== this.pointerId) return null;
    const target = this.move(input, targets, revision, enabled); this.cancel(); return target?.command ?? null;
  }
}
