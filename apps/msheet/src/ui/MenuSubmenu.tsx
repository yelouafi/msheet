import { createPortal } from "react-dom";
import {
  useEffect,
  useId,
  useLayoutEffect,
  useRef,
  useState,
  type AriaRole,
  type ReactNode,
} from "react";
import {
  focusMenuElement,
  focusRelativeMenuElement,
  getFocusableMenuElements,
} from "./menu-keyboard";

const VIEWPORT_PADDING = 8;

function scheduleMenuFocus(callback: FrameRequestCallback) {
  if (typeof window === "undefined") return;
  const schedule = window.requestAnimationFrame
    ?? ((handler: FrameRequestCallback) => window.setTimeout(() => handler(0), 0));
  schedule(callback);
}

interface MenuSubmenuRenderProps {
  close: () => void;
}

interface MenuSubmenuProps {
  ownerId: string;
  menuLabel: string;
  triggerContent: ReactNode;
  children: ReactNode | ((props: MenuSubmenuRenderProps) => ReactNode);
  disabled?: boolean;
  placement?: "right" | "bottom";
  width?: number;
  triggerClassName?: string;
  menuClassName?: string;
  triggerTestId?: string;
  menuTestId?: string;
  triggerRole?: AriaRole;
  closeSignal?: string | number | boolean;
}

export function MenuSubmenu({
  ownerId,
  menuLabel,
  triggerContent,
  children,
  disabled = false,
  placement = "right",
  width = 176,
  triggerClassName = "",
  menuClassName = "",
  triggerTestId,
  menuTestId,
  triggerRole,
  closeSignal,
}: MenuSubmenuProps) {
  const menuId = useId();
  const triggerRef = useRef<HTMLButtonElement>(null);
  const submenuRef = useRef<HTMLDivElement>(null);
  const pendingFocusRef = useRef<"first" | "last" | null>(null);
  const suppressNextClickRef = useRef(false);
  const [open, setOpen] = useState(false);
  const [position, setPosition] = useState({ left: 0, top: 0 });

  useEffect(() => {
    if (disabled) {
      setOpen(false);
    }
  }, [disabled]);

  useEffect(() => {
    setOpen(false);
  }, [closeSignal]);

  useEffect(() => {
    if (!open || !pendingFocusRef.current) return;

    scheduleMenuFocus(() => {
      const focusTarget = pendingFocusRef.current;
      pendingFocusRef.current = null;
      const items = submenuRef.current
        ? getFocusableMenuElements(submenuRef.current)
        : [];
      focusMenuElement(focusTarget === "last" ? items[items.length - 1] : items[0]);
    });
  }, [open]);

  useLayoutEffect(() => {
    if (!open || typeof window === "undefined") return;

    const trigger = triggerRef.current;
    if (!trigger) return;

    const triggerRect = trigger.getBoundingClientRect();
    const submenuHeight = submenuRef.current?.offsetHeight ?? 160;
    const submenuWidth = submenuRef.current?.offsetWidth ?? width;

    if (placement === "bottom") {
      const openBelow =
        triggerRect.bottom + submenuHeight <= window.innerHeight - VIEWPORT_PADDING;
      const left = Math.min(
        window.innerWidth - submenuWidth - VIEWPORT_PADDING,
        Math.max(VIEWPORT_PADDING, triggerRect.left),
      );
      const top = openBelow
        ? Math.min(
            window.innerHeight - submenuHeight - VIEWPORT_PADDING,
            triggerRect.bottom + 4,
          )
        : Math.max(VIEWPORT_PADDING, triggerRect.top - submenuHeight - 4);

      setPosition({ left, top });
      return;
    }

    const openRight = triggerRect.right + submenuWidth <= window.innerWidth - VIEWPORT_PADDING;
    const top = Math.min(
      window.innerHeight - submenuHeight - VIEWPORT_PADDING,
      Math.max(VIEWPORT_PADDING, triggerRect.top - 4),
    );

    setPosition({
      left: openRight ? triggerRect.right - 6 : triggerRect.left - submenuWidth + 6,
      top,
    });
  }, [open, placement, width]);

  function close() {
    setOpen(false);
  }

  function openAndFocus(focusTarget: "first" | "last" = "first") {
    pendingFocusRef.current = focusTarget;
    setOpen(true);
    if (open) {
      scheduleMenuFocus(() => {
        const items = submenuRef.current
          ? getFocusableMenuElements(submenuRef.current)
          : [];
        focusMenuElement(focusTarget === "last" ? items[items.length - 1] : items[0]);
      });
    }
  }

  function suppressNextKeyboardClick() {
    suppressNextClickRef.current = true;
    window.setTimeout(() => {
      suppressNextClickRef.current = false;
    }, 250);
  }

  function focusRelativeItem(direction: -1 | 1) {
    const items = submenuRef.current
      ? getFocusableMenuElements(submenuRef.current)
      : [];
    focusRelativeMenuElement(
      items,
      document.activeElement instanceof HTMLElement ? document.activeElement : null,
      direction,
    );
  }

  const content = typeof children === "function" ? children({ close }) : children;

  return (
    <>
      <button
        ref={triggerRef}
        type="button"
        data-testid={triggerTestId}
        role={triggerRole}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={open ? menuId : undefined}
        disabled={disabled}
        className={triggerClassName}
        onClick={(event) => {
          if (event.detail === 0 || suppressNextClickRef.current) {
            suppressNextClickRef.current = false;
            return;
          }
          suppressNextClickRef.current = false;
          if (disabled) return;
          setOpen((current) => !current);
        }}
        onKeyDown={(event) => {
          if (disabled) return;
          if (event.key === "ArrowRight" || event.key === "Enter" || event.key === " ") {
            event.preventDefault();
            if (event.key === "Enter" || event.key === " ") {
              suppressNextKeyboardClick();
            }
            openAndFocus("first");
          }
          if (event.key === "ArrowDown") {
            event.preventDefault();
            openAndFocus("first");
          }
          if (event.key === "ArrowUp") {
            event.preventDefault();
            openAndFocus("last");
          }
          if (event.key === "ArrowLeft") {
            event.preventDefault();
            setOpen(false);
          }
        }}
      >
        {triggerContent}
      </button>
      {open && typeof document !== "undefined"
        ? createPortal(
            <div
              id={menuId}
              ref={submenuRef}
              data-menu-owned-by={ownerId}
              data-menu-portal-owned-by={ownerId}
              data-testid={menuTestId}
              role="menu"
              aria-label={menuLabel}
              className={menuClassName}
              style={{
                left: `${position.left}px`,
                top: `${position.top}px`,
                width: `${width}px`,
              }}
              onPointerDown={(event) => event.stopPropagation()}
              onMouseDown={(event) => event.stopPropagation()}
              onKeyDown={(event) => {
                if (event.key === "ArrowLeft" || event.key === "Escape") {
                  event.preventDefault();
                  event.stopPropagation();
                  close();
                  triggerRef.current?.focus();
                  return;
                }
                if (event.key === "ArrowDown") {
                  event.preventDefault();
                  event.stopPropagation();
                  focusRelativeItem(1);
                  return;
                }
                if (event.key === "ArrowUp") {
                  event.preventDefault();
                  event.stopPropagation();
                  focusRelativeItem(-1);
                  return;
                }
                if (event.key === "Home") {
                  event.preventDefault();
                  event.stopPropagation();
                  focusMenuElement(getFocusableMenuElements(event.currentTarget)[0]);
                  return;
                }
                if (event.key === "End") {
                  event.preventDefault();
                  event.stopPropagation();
                  const items = getFocusableMenuElements(event.currentTarget);
                  focusMenuElement(items[items.length - 1]);
                }
              }}
            >
              {content}
            </div>,
            document.body,
          )
        : null}
    </>
  );
}
