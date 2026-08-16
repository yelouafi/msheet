import { useEffect, useRef } from "react";

interface ReferencePickerInteractionsOptions {
  active: boolean;
  containerRef?: { current: HTMLElement | null };
  onCancel: () => void;
  onCommit: () => void;
}

export function useReferencePickerInteractions({
  active,
  containerRef,
  onCancel,
  onCommit,
}: ReferencePickerInteractionsOptions): void {
  const cancelRef = useRef(onCancel);
  const commitRef = useRef(onCommit);
  cancelRef.current = onCancel;
  commitRef.current = onCommit;

  useEffect(() => {
    if (!active) return undefined;

    const handlePointerUp = (event: Event) => {
      if (event.target instanceof Node && containerRef?.current?.contains(event.target)) return;
      commitRef.current();
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      event.preventDefault();
      cancelRef.current();
    };
    document.addEventListener("pointerup", handlePointerUp);
    document.addEventListener("mouseup", handlePointerUp);
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("pointerup", handlePointerUp);
      document.removeEventListener("mouseup", handlePointerUp);
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [active, containerRef]);
}
