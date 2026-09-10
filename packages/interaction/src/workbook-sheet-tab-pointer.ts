export interface WorkbookSheetTabPointer {
  readonly pointerId: number;
  readonly x: number;
  readonly y: number;
}
/** Host-measured tab chrome, in visible order. No grid coordinates or DOM objects. */
export interface WorkbookSheetTabHitTarget {
  readonly sheetId: string;
  readonly midpoint: number;
}
export interface WorkbookSheetTabDrag {
  readonly sheetId: string;
  readonly beforeSheetId: string | null;
}

/** Turns a tab pointer gesture into a session move command without activation. */
export class WorkbookSheetTabPointerController {
  private gesture: {start: WorkbookSheetTabPointer; sheetId: string; order: string[]; dragging: boolean} | null = null;
  begin(input: WorkbookSheetTabPointer, sheetId: string, order: readonly string[], enabled: boolean): boolean {
    if (!Number.isFinite(input.x) || !Number.isFinite(input.y) || this.gesture || !enabled || order.length < 2 || !order.includes(sheetId)) return false;
    this.gesture = {start: {...input}, sheetId, order: [...order], dragging: false};
    return true;
  }
  get dragging(): boolean {return this.gesture?.dragging ?? false;}
  get pointerId(): number | null {return this.gesture?.start.pointerId ?? null;}
  cancel(): void {this.gesture = null;}
  reconcile(order: readonly string[], enabled: boolean): boolean {
    const gesture = this.gesture;
    if (!gesture) return false;
    if (!enabled || order.length !== gesture.order.length || order.some((id, i) => id !== gesture.order[i])) {
      this.cancel(); return false;
    }
    return true;
  }
  move(input: WorkbookSheetTabPointer, targets: readonly WorkbookSheetTabHitTarget[], enabled: boolean): WorkbookSheetTabDrag | null {
    const gesture = this.gesture;
    if (!gesture || input.pointerId !== gesture.start.pointerId) return null;
    if (!Number.isFinite(input.x) || !Number.isFinite(input.y) || !this.reconcile(targets.map(target => target.sheetId), enabled) || targets.some(target => !Number.isFinite(target.midpoint))) {
      this.cancel(); return null;
    }
    if (!gesture.dragging && Math.hypot(input.x - gesture.start.x, input.y - gesture.start.y) < 6) return null;
    gesture.dragging = true;
    return {sheetId: gesture.sheetId,
      beforeSheetId: targets.find(target => target.sheetId !== gesture.sheetId && input.x < target.midpoint)?.sheetId ?? null};
  }
  finish(input: WorkbookSheetTabPointer, targets: readonly WorkbookSheetTabHitTarget[], enabled: boolean) {
    if (input.pointerId !== this.pointerId) return null;
    const preview = this.move(input, targets, enabled), order = this.gesture?.order;
    this.cancel();
    if (!preview || !order) return null;
    const index = order.indexOf(preview.sheetId);
    if ((order[index + 1] ?? null) === preview.beforeSheetId) return null;
    return {kind: "sheet.moveBefore" as const, ...preview};
  }
}
