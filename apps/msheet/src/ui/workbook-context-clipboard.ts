import {handleWorkbookTextCutEvent} from "./workbook-text-copy-event";
import type {WorkbookInteractionController} from "@msheet/interaction";
import {handleWorkbookTextPasteEvent} from "./workbook-text-paste-event";

/** Prefer native events: some browsers expose private rich flavors only in
 * paste events, not through the async Clipboard API. The async fallback still
 * refuses a changed destination after reading system data. */
export async function runWorkbookContextClipboard(mode: "copy" | "cut" | "paste", controller: WorkbookInteractionController,
  isCurrent: () => boolean, focusGrid: () => void) {
  if (!isCurrent()) throw new Error("The clipboard selection changed.");
  if (mode !== "paste") {
    focusGrid();
    if (!isCurrent()) throw new Error("The clipboard selection changed while focusing the grid.");
    // Canvas grids are not native editors, so WebKit rejects execCommand("cut").
    // Use the native copy transport while the session captures cut semantics.
    let handled = mode === "copy", message = "Clipboard access is unavailable. Use the keyboard shortcut.";
    const captureCut = (event: ClipboardEvent) => {
      if (!isCurrent()) return;
      const result = handleWorkbookTextCutEvent(event, controller, "grid");
      handled = result?.status === "cut";
      if (result?.status === "rejected") message = result.message;
    };
    if (mode === "cut") document.addEventListener("copy", captureCut, true);
    try {if (!document.execCommand("copy") || !handled) throw new Error(message);}
    finally {document.removeEventListener("copy", captureCut, true);}
    return null;
  }
  focusGrid();
  if (!isCurrent()) throw new Error("The paste destination changed while focusing the grid.");
  try {
    if (typeof document.execCommand === "function" && document.execCommand("paste")) return null;
  } catch {
    // A browser may disallow native programmatic paste but permit its async API.
  }
  const values = new Map<string, string>();
  if (navigator.clipboard?.read) {
    for (const item of await navigator.clipboard.read()) {
      for (const type of item.types) {
        const normalized = type.startsWith("web ") ? type.slice(4) : type;
        if (normalized === "text/plain" || normalized.startsWith("application/x-msheet"))
          values.set(normalized, await (await item.getType(type)).text());
      }
      if (values.has("text/plain")) break;
    }
  } else if (navigator.clipboard?.readText) values.set("text/plain", await navigator.clipboard.readText());
  else throw new Error("Clipboard access is unavailable. Use the keyboard shortcut.");
  if (!isCurrent()) throw new Error("The paste destination changed while reading the clipboard.");
  const operation = handleWorkbookTextPasteEvent({defaultPrevented: false, preventDefault() {},
    clipboardData: {types: [...values.keys()], getData: type => values.get(type) ?? ""}}, controller, "grid");
  if (!operation) throw new Error("The clipboard does not contain spreadsheet text.");
  return operation;
}
