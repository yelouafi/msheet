import {useCallback, useEffect, useLayoutEffect, useRef, useState, type ReactNode} from "react";
import {ChevronDownIcon} from "./icons";
import {Menu} from "./kit/Menu";
import {Popover} from "./kit/Popover";
import {focusMenuItem} from "./kit/use-menu";

/** A compact toolbar menu button. Its caller supplies already-derived command choices as kit MenuItems. */
export function WorkbookToolbarMenu({label, icon, children, disabled = false, testId}: {
  label: string; icon: ReactNode; children: ReactNode; disabled?: boolean; testId?: string;
}) {
  const trigger = useRef<HTMLButtonElement>(null), menu = useRef<HTMLDivElement>(null), [open, setOpen] = useState(false);
  const focusOnOpen = useRef<"first" | "last" | undefined>(undefined);
  const close = useCallback(() => setOpen(false), []);
  useLayoutEffect(() => {
    if (!open || !focusOnOpen.current) return;
    focusMenuItem(menu.current, focusOnOpen.current);
    focusOnOpen.current = undefined;
  }, [open]);
  useEffect(() => {if (disabled) setOpen(false);}, [disabled]);
  return <div data-testid={testId} className="relative">
    <button ref={trigger} type="button" title={label} aria-label={label} aria-haspopup="menu" aria-expanded={open} disabled={disabled}
      className="flex h-[26px] min-w-7 items-center justify-center gap-0.5 rounded-control px-1 enabled:hover:bg-surface-active disabled:cursor-not-allowed disabled:opacity-40"
      onKeyDown={event => {
        if (!["ArrowDown", "ArrowUp", "Enter", " "].includes(event.key)) return;
        event.preventDefault(); event.stopPropagation();
        const target = event.key === "ArrowUp" ? "last" : "first";
        if (open) focusMenuItem(menu.current, target);
        else {focusOnOpen.current = target; setOpen(true);}
      }}
      onClick={() => setOpen(value => !value)}>{icon}<ChevronDownIcon /></button>
    <Popover open={open} keepMounted anchorRef={trigger} onClose={close} className="w-60 max-w-[85vw]">
      {/* Hidden itself as well, so queries for open menus (`[role="menu"]:not([hidden])`) skip it. */}
      <Menu ref={menu} label={label} surface={false} hidden={!open} className="p-1" onItemActivated={close}>{children}</Menu>
    </Popover>
  </div>;
}
