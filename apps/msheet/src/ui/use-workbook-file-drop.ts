import {useEffect, useRef, useState} from "react";
import {carriesFiles} from "../file-drag-guard";

/** The dropped files in order; folders (and other non-file entries the browser reports as files) are marked unsupported. */
function droppedFiles(transfer: DataTransfer): {files: File[]; unsupported: Set<File>} {
  const files: File[] = [], unsupported = new Set<File>();
  const items = transfer.items ? Array.from(transfer.items).filter(item => item.kind === "file") : [];
  if (items.length) for (const item of items) {
    const file = item.getAsFile();
    if (!file) continue;
    files.push(file);
    if (typeof item.webkitGetAsEntry === "function" && item.webkitGetAsEntry()?.isDirectory) unsupported.add(file);
  } else files.push(...Array.from(transfer.files ?? []));
  return {files, unsupported};
}

/**
 * Files dragged over the window. Every file drag has its `dragenter`, `dragover` and `drop` cancelled in the window's
 * capture phase (the page-wide guard in file-drag-guard.ts does so too, before the workspace exists); other drags are
 * left alone. While `canOpen()` answers true the drag shows as a copy and `shown` is true (the caller renders the overlay);
 * otherwise the drop effect is "none" and a drop is ignored. The overlay goes on drop, when the drag leaves the window
 * or ends, on Escape (which also ignores the drop that may follow), and at the first render where `canOpen()` answers
 * false (an edit starts, a modal opens, the host locks). Crossing child elements does not hide it: the hook counts
 * entries and exits.
 */
export function useWorkbookFileDrop({canOpen, onDrop}: {
  canOpen: () => boolean; onDrop: (files: File[], unsupported: ReadonlySet<File>) => void;
}): {shown: boolean} {
  const [shown, setShown] = useState(false);
  const latest = useRef({canOpen, onDrop}); latest.current = {canOpen, onDrop};
  const hide = useRef(() => {});
  // Each render may have made opening unavailable mid-drag: hide at once rather than on the next drag event.
  useEffect(() => {if (!latest.current.canOpen()) hide.current();});
  useEffect(() => {
    let depth = 0, dismissed = false, showing = false;
    const show = (next: boolean) => {if (showing !== next) {showing = next; setShown(next);}};
    hide.current = () => show(false);
    const reset = () => {depth = 0; dismissed = false; show(false);};
    const hover = (event: DragEvent) => {
      event.preventDefault();
      const allowed = !dismissed && latest.current.canOpen();
      if (event.dataTransfer) event.dataTransfer.dropEffect = allowed ? "copy" : "none";
      show(allowed);
    };
    const enter = (event: Event) => {if (carriesFiles(event)) {depth++; hover(event);}};
    const over = (event: Event) => {if (carriesFiles(event)) hover(event);};
    const leave = (event: Event) => {if (carriesFiles(event) && --depth <= 0) reset();};
    const drop = (event: Event) => {
      if (!carriesFiles(event)) return;
      event.preventDefault();
      const allowed = !dismissed && latest.current.canOpen();
      reset();
      if (allowed && event.dataTransfer) {
        const {files, unsupported} = droppedFiles(event.dataTransfer);
        latest.current.onDrop(files, unsupported);
      }
    };
    const end = () => reset();
    const key = (event: KeyboardEvent) => {
      if (event.key !== "Escape" || !showing) return;
      event.preventDefault(); event.stopPropagation();
      dismissed = true; show(false);
    };
    const listeners = [["dragenter", enter], ["dragover", over], ["dragleave", leave], ["drop", drop], ["dragend", end], ["keydown", key]] as const;
    for (const [type, listener] of listeners) window.addEventListener(type, listener as EventListener, true);
    return () => {for (const [type, listener] of listeners) window.removeEventListener(type, listener as EventListener, true);};
  }, []);
  return {shown};
}
