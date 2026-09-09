export type WorkbookObjectResizeHandle = "n" | "ne" | "e" | "se" | "s" | "sw" | "w" | "nw";
export interface WorkbookObjectPointerInput {readonly pointerId: number; readonly x: number; readonly y: number}
export interface WorkbookObjectPointerTarget {readonly objectId: string; readonly handle: WorkbookObjectResizeHandle | null}
/** Pointer ownership and gesture deltas; geometry and commands remain external. */
export class WorkbookObjectPointerController {
  #start: (WorkbookObjectPointerInput & WorkbookObjectPointerTarget) | null = null;
  begin(input: WorkbookObjectPointerInput & WorkbookObjectPointerTarget) {
    if (this.#start || ![input.pointerId, input.x, input.y].every(Number.isFinite)) return false;
    this.#start = {...input}; return true;
  }
  move(input: WorkbookObjectPointerInput) {
    const start = this.#start;
    if (!start || start.pointerId !== input.pointerId || ![input.x, input.y].every(Number.isFinite)) return null;
    return {objectId: start.objectId, mode: start.handle ? "resize" as const : "move" as const, handle: start.handle,
      deltaX: input.x - start.x, deltaY: input.y - start.y};
  }
  finish(input: WorkbookObjectPointerInput) {
    const result = this.move(input); if (result) this.#start = null; return result;
  }
  cancel(pointerId?: number) {
    if (!this.#start || pointerId !== undefined && pointerId !== this.#start.pointerId) return false;
    this.#start = null; return true;
  }
}
