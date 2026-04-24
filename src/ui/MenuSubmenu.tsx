import { createPortal } from "react-dom";
import {
  useEffect,
  useLayoutEffect,
  useRef,
  useState,
  type AriaRole,
  type ReactNode,
} from "react";

const VIEWPORT_PADDING = 8;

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
  const triggerRef = useRef<HTMLButtonElement>(null);
  const submenuRef = useRef<HTMLDivElement>(null);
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
        disabled={disabled}
        className={triggerClassName}
        onClick={() => {
          if (disabled) return;
          setOpen((current) => !current);
        }}
        onKeyDown={(event) => {
          if (disabled) return;
          if (event.key === "ArrowRight" || event.key === "Enter" || event.key === " ") {
            event.preventDefault();
            setOpen(true);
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
                  close();
                  triggerRef.current?.focus();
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
