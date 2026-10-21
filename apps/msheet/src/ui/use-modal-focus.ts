import type {RefObject} from "react";
import {useFocusScope} from "./kit/use-focus-scope";

/** Thin adapter over the kit's `useFocusScope` for dialogs not yet on `ModalDialog` (removed when the last caller migrates). */
export function useModalFocus({containerRef, initialFocusRef, onClose, onInitialFocus, onReturnFocus}: {
  containerRef: RefObject<HTMLElement | null>; initialFocusRef?: RefObject<HTMLElement | null>;
  onClose(): void; onInitialFocus?(): void; onReturnFocus?(): void;
}): {closeAndRestoreFocus(): void} {
  const {close} = useFocusScope({mode: "modal", containerRef, initialFocusRef, onClose, onInitialFocus, onReturnFocus});
  return {closeAndRestoreFocus: close};
}
