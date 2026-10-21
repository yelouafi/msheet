import {useFocusScope} from "./kit/use-focus-scope";

/** Thin adapter over the kit's `useFocusScope` for popovers not yet migrated (removed when the last caller migrates). */
export function usePopoverFocus({escapeIgnoreSelector, onClose, onReturnFocus, ownerId}: {
  escapeIgnoreSelector?: string; onClose(): void; onReturnFocus?(): void; ownerId: string;
}): {closeAndRestoreFocus(): void} {
  const {close} = useFocusScope({mode: "popover", ownerId, escapeIgnoreSelector, onClose, onReturnFocus});
  return {closeAndRestoreFocus: close};
}
