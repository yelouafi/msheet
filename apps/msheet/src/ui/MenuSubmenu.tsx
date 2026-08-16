import { createPortal } from "react-dom";
import {
  useCallback,
  useEffect,
  useId,
  useLayoutEffect,
  useRef,
  useState,
  type AriaRole,
  type Dispatch,
  type ReactNode,
  type SetStateAction,
} from "react";
import {
  getMenuSubmenuPosition,
  MENU_SUBMENU_FALLBACK_HEIGHT,
  type MenuSubmenuPlacement,
} from "./menu-submenu-layout";
import { useMenuSubmenuFocus } from "./use-menu-submenu-focus";

interface MenuSubmenuRenderProps {
  close: () => void;
}

interface MenuSubmenuProps {
  ownerId: string;
  menuLabel: string;
  triggerContent: ReactNode;
  children: ReactNode | ((props: MenuSubmenuRenderProps) => ReactNode);
  disabled?: boolean;
  placement?: MenuSubmenuPlacement;
  width?: number;
  triggerClassName?: string;
  menuClassName?: string;
  triggerTestId?: string;
  menuTestId?: string;
  triggerRole?: AriaRole;
  closeSignal?: string | number | boolean;
  open?: boolean;
  openOnHover?: boolean;
  menuCategory?: string;
  onOpenChange?: (open: boolean) => void;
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
  open: controlledOpen,
  openOnHover = false,
  menuCategory,
  onOpenChange,
}: MenuSubmenuProps) {
  const menuId = useId();
  const triggerRef = useRef<HTMLButtonElement>(null);
  const submenuRef = useRef<HTMLDivElement>(null);
  const suppressNextClickRef = useRef(false);
  const [uncontrolledOpen, setUncontrolledOpen] = useState(false);
  const open = controlledOpen ?? uncontrolledOpen;
  const setOpen = useCallback<Dispatch<SetStateAction<boolean>>>((nextValue) => {
    if (controlledOpen !== undefined) {
      const next = typeof nextValue === "function" ? nextValue(controlledOpen) : nextValue;
      if (next !== controlledOpen) onOpenChange?.(next);
      return;
    }
    setUncontrolledOpen((current) => {
      const next = typeof nextValue === "function" ? nextValue(current) : nextValue;
      if (next !== current) onOpenChange?.(next);
      return next;
    });
  }, [controlledOpen, onOpenChange]);
  const [position, setPosition] = useState({ left: 0, top: 0 });
  const {
    focusItem,
    focusRelativeItem,
    openAndFocus,
  } = useMenuSubmenuFocus({
    open,
    setOpen,
    submenuRef,
  });

  useEffect(() => {
    if (disabled) {
      setOpen(false);
    }
  }, [disabled]);

  useEffect(() => {
    setOpen(false);
  }, [closeSignal]);

  useLayoutEffect(() => {
    if (!open || typeof window === "undefined") return;

    const trigger = triggerRef.current;
    if (!trigger) return;

    const triggerRect = trigger.getBoundingClientRect();
    const submenuHeight = submenuRef.current?.offsetHeight ?? MENU_SUBMENU_FALLBACK_HEIGHT;
    const submenuWidth = submenuRef.current?.offsetWidth ?? width;
    setPosition(getMenuSubmenuPosition({
      placement,
      submenuHeight,
      submenuWidth,
      triggerRect,
      viewportHeight: window.innerHeight,
      viewportWidth: window.innerWidth,
    }));
  }, [open, placement, width]);

  function close() {
    setOpen(false);
  }

  function suppressNextKeyboardClick() {
    suppressNextClickRef.current = true;
    window.setTimeout(() => {
      suppressNextClickRef.current = false;
    }, 250);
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
          if (openOnHover) setOpen(true);
          else setOpen((current) => !current);
        }}
        onMouseEnter={() => {
          if (openOnHover && !disabled) setOpen(true);
        }}
        onKeyDown={(event) => {
          if (disabled) return;
          if (event.key === "ArrowRight" || event.key === "Enter" || event.key === " ") {
            event.preventDefault();
            event.stopPropagation();
            if (event.key === "Enter" || event.key === " ") {
              suppressNextKeyboardClick();
            }
            openAndFocus("first");
          }
          if (event.key === "ArrowDown") {
            event.preventDefault();
            event.stopPropagation();
            openAndFocus("first");
          }
          if (event.key === "ArrowUp") {
            event.preventDefault();
            event.stopPropagation();
            openAndFocus("last");
          }
          if (event.key === "ArrowLeft") {
            event.preventDefault();
            event.stopPropagation();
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
              data-menu-category={menuCategory}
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
                  focusItem("first", event.currentTarget);
                  return;
                }
                if (event.key === "End") {
                  event.preventDefault();
                  event.stopPropagation();
                  focusItem("last", event.currentTarget);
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
