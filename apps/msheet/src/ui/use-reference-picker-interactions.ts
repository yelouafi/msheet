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
      cancelRef.current();
    };
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [active]);
}
