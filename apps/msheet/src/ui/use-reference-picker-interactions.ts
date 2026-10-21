import { useEffect, useRef } from "react";

interface ReferencePickerInteractionsOptions {
  active: boolean;
  onCancel: () => void;
  /** Whether the dialog that owns the picker is the topmost surface; a surface above it (the command finder) owns Escape. */
  isTopmost?: () => boolean;
}

export function useReferencePickerInteractions({
  active,
  onCancel,
  isTopmost,
}: ReferencePickerInteractionsOptions): void {
  const latest = useRef({onCancel, isTopmost});
  latest.current = {onCancel, isTopmost};

  useEffect(() => {
    if (!active) return undefined;

    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape" || event.defaultPrevented) return;
      if (latest.current.isTopmost?.() === false) return;
      event.preventDefault();
      event.stopPropagation();
      latest.current.onCancel();
    };
    // Picking owns Escape even when the grid would consume it for clipboard
    // cancellation. Observe it before the grid's React key handler.
    document.addEventListener("keydown", handleKeyDown, true);
    return () => {
      document.removeEventListener("keydown", handleKeyDown, true);
    };
  }, [active]);
}
