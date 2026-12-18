/** Drag events as the browser fires them for tests; jsdom has no DragEvent, so the data transfer is attached by hand. */
export type DragResult = {prevented: boolean; dropEffect: string};
/** Fires the three events a drop makes (enter, over, drop) on `target` and reports whether each was cancelled. */
export function dragSequence(target: EventTarget, types: string[]): DragResult[] {
  return (["dragenter", "dragover", "drop"] as const).map(type => {
    const event = new Event(type, {bubbles: true, cancelable: true}), dataTransfer = {types, files: [], dropEffect: "copy"};
    Object.defineProperty(event, "dataTransfer", {value: dataTransfer});
    target.dispatchEvent(event);
    return {prevented: event.defaultPrevented, dropEffect: dataTransfer.dropEffect};
  });
}
/** A file drag on a page that cannot open it: every event cancelled, shown as "no drop". */
export const CANCELLED_FILE_DRAG: DragResult[] = [{prevented: true, dropEffect: "none"}, {prevented: true, dropEffect: "none"}, {prevented: true, dropEffect: "copy"}];
/** A text drag: left to the page. */
export const UNTOUCHED_DRAG: DragResult[] = [{prevented: false, dropEffect: "copy"}, {prevented: false, dropEffect: "copy"}, {prevented: false, dropEffect: "copy"}];
