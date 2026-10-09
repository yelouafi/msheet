import { useEffect, useRef } from "react";

interface ReferencePickerInteractionsOptions {
  active: boolean;
  onCancel: () => void;
}

export function useReferencePickerInteractions({
  active,
  onCancel,
}: ReferencePickerInteractionsOptions): void {
  const cancelRef = useRef(onCancel);
  cancelRef.current = onCancel;

  useEffect(() => {
    if (!active) return undefined;

    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape" || event.defaultPrevented) return;
      event.preventDefault();
      event.stopPropagation();
      cancelRef.current();
    };
    // Picking owns Escape even when the grid would consume it for clipboard
    // cancellation. Observe it before the grid's React key handler.
    document.addEventListener("keydown", handleKeyDown, true);
    return () => {
      document.removeEventListener("keydown", handleKeyDown, true);
    };
  }, [active]);
}
