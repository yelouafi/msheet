import {useEffect, useLayoutEffect, useRef, useState, type ReactNode} from "react";
import {ChevronDownIcon} from "./icons";
import {useDetailsPopup} from "./use-details-popup";
import {useDismissibleMenu} from "./toolbar-primitives";
import {handleMenuKeyboardNavigation, MENU_SURFACE_CLASS} from "./menu-primitives";

/** A compact toolbar popup. Its caller supplies already-derived command choices. */
export function WorkbookToolbarMenu({label, icon, children, disabled = false, testId}: {
  label: string; icon: ReactNode; children: ReactNode; disabled?: boolean; testId?: string;
}) {
  const {root, left, maxHeight, measure} = useDetailsPopup(240), [open, setOpen] = useState(false);
  const focusOnOpen = useRef<"first" | "last" | undefined>(undefined);
  useDismissibleMenu(open, root, setOpen);
  useLayoutEffect(() => {
    if (!open || !focusOnOpen.current) return;
    const items = root.current?.querySelectorAll<HTMLButtonElement>('button[role^="menuitem"]:not(:disabled)');
    (focusOnOpen.current === "first" ? items?.[0] : items?.[items.length - 1])?.focus();
    focusOnOpen.current = undefined;
  }, [open]);
  useEffect(() => {if (disabled) setOpen(false);}, [disabled]);
  return <details ref={root} open={open} data-testid={testId} className="relative" onToggle={measure} onKeyDown={event => {
    if (event.key === "Escape" && open) {event.preventDefault(); event.stopPropagation(); setOpen(false); root.current?.querySelector("summary")?.focus();}
  }}>
    <summary role="button" title={label} aria-label={label} aria-haspopup="menu" aria-expanded={open} aria-disabled={disabled || undefined} tabIndex={disabled ? -1 : 0}
      className={`flex h-[26px] min-w-7 cursor-pointer list-none items-center justify-center gap-0.5 rounded px-1 [&::-webkit-details-marker]:hidden ${disabled ? "opacity-40" : "hover:bg-gray-200"}`}
      onKeyDown={event => {
        if (!disabled && ["ArrowDown", "ArrowUp", "Enter", " "].includes(event.key)) {
          event.preventDefault(); event.stopPropagation();
          const target = event.key === "ArrowUp" ? "last" : "first";
          if (open) {
            const items = root.current?.querySelectorAll<HTMLButtonElement>('button[role^="menuitem"]:not(:disabled)');
            (target === "first" ? items?.[0] : items?.[items.length - 1])?.focus();
          } else {focusOnOpen.current = target; setOpen(true);}
        }
      }}
      onClick={event => {event.preventDefault(); if (!disabled) setOpen(value => !value);}}>{icon}<ChevronDownIcon /></summary>
    <div role="menu" aria-label={label} hidden={!open} style={{left, maxHeight}} className={`absolute top-full z-50 mt-1 w-60 max-w-[85vw] overflow-auto ${MENU_SURFACE_CLASS}`}
      onKeyDown={handleMenuKeyboardNavigation} onClick={event => {
        if ((event.target as Element).closest('button[role^="menuitem"]:not(:disabled)')) setOpen(false);
      }}>{children}</div>
  </details>;
}
