/** Whether a drag carries files from outside the page (text, cell and other in-page drags carry none). */
export const carriesFiles = (event: Event): event is DragEvent => {
  const types = (event as DragEvent).dataTransfer?.types;
  return !!types && Array.from(types).includes("Files");
};

const installs = new WeakMap<Window, {count: number; remove(): void}>();

/**
 * Cancels every file drag (`dragenter`, `dragover`, `drop`) in the window's capture phase and shows it as "no drop", so
 * the browser never navigates to or downloads a dropped file, whatever the page shows. Other drags are left alone. The
 * workspace adds its own listeners after these to accept a drop it can open. Installing again while installed only
 * counts; the listeners go when every install has been released.
 */
export function installFileDragGuard(target: Window = window): () => void {
  let entry = installs.get(target);
  if (!entry) {
    const cancel = (event: Event) => {
      if (!carriesFiles(event)) return;
      event.preventDefault();
      if (event.type !== "drop" && event.dataTransfer) event.dataTransfer.dropEffect = "none";
    };
    const types = ["dragenter", "dragover", "drop"] as const;
    for (const type of types) target.addEventListener(type, cancel, true);
    const created = {count: 0, remove: () => {for (const type of types) target.removeEventListener(type, cancel, true);}};
    installs.set(target, created);
    entry = created;
  }
  const current = entry;
  current.count++;
  let released = false;
  return () => {
    if (released) return;
    released = true;
    if (--current.count === 0) {current.remove(); installs.delete(target);}
  };
}
