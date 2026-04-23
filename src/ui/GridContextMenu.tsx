import { useEffect, useLayoutEffect, useRef, useState } from "react";
import { createPortal } from "react-dom";
import type { SpreadsheetPasteSpecialMode } from "../engine/SpreadsheetEngine";
import { ChevronRightIcon } from "./icons";
import { useUiStrings } from "./ui-i18n";

const MENU_WIDTH = 188;
const SUBMENU_WIDTH = 172;
const VIEWPORT_PADDING = 8;

interface GridContextMenuProps {
  x: number;
  y: number;
  canPasteSpecial: boolean;
  onClose: () => void;
  onCopy: () => void;
  onCut: () => void;
  onPaste: () => void;
  onPasteSpecial: (mode: SpreadsheetPasteSpecialMode) => void;
}

function getPasteSpecialModes(): readonly SpreadsheetPasteSpecialMode[] {
  return ["values", "formats", "formula", "column-width"];
}

export function GridContextMenu({
  x,
  y,
  canPasteSpecial,
  onClose,
  onCopy,
  onCut,
  onPaste,
  onPasteSpecial,
}: GridContextMenuProps) {
  const { t } = useUiStrings();
  const rootRef = useRef<HTMLDivElement>(null);
  const pasteSpecialRef = useRef<HTMLDivElement>(null);
  const submenuRef = useRef<HTMLDivElement>(null);
  const [submenuOpen, setSubmenuOpen] = useState(false);
  const [position, setPosition] = useState({ left: x, top: y });
  const [submenuPosition, setSubmenuPosition] = useState({ left: MENU_WIDTH - 6, top: 0 });

  const getPasteSpecialLabel = (mode: SpreadsheetPasteSpecialMode) => {
    switch (mode) {
      case "values":
        return t("toolbar.pasteSpecial.values");
      case "formats":
        return t("toolbar.pasteSpecial.formats");
      case "formula":
        return t("toolbar.pasteSpecial.formulas");
      case "column-width":
        return t("toolbar.pasteSpecial.columnWidths");
    }
  };

  useLayoutEffect(() => {
    if (typeof window === "undefined") return;
    const menuHeight = rootRef.current?.offsetHeight ?? 220;
    const left = Math.min(
      window.innerWidth - MENU_WIDTH - VIEWPORT_PADDING,
      Math.max(VIEWPORT_PADDING, x),
    );
    const top = Math.min(
      window.innerHeight - menuHeight - VIEWPORT_PADDING,
      Math.max(VIEWPORT_PADDING, y),
    );
    setPosition({ left, top });
  }, [x, y]);

  useLayoutEffect(() => {
    if (!submenuOpen || typeof window === "undefined") return;
    const trigger = pasteSpecialRef.current;
    if (!trigger) return;

    const triggerRect = trigger.getBoundingClientRect();
    const submenuHeight = submenuRef.current?.offsetHeight ?? 160;
    const openRight =
      triggerRect.right + SUBMENU_WIDTH <= window.innerWidth - VIEWPORT_PADDING;
    const viewportTop = Math.min(
      window.innerHeight - submenuHeight - VIEWPORT_PADDING,
      Math.max(VIEWPORT_PADDING, triggerRect.top - 4),
    );

    setSubmenuPosition({
      left: openRight ? triggerRect.width - 6 : -SUBMENU_WIDTH + 6,
      top: viewportTop - triggerRect.top,
    });
  }, [submenuOpen, position.left, position.top]);

  useEffect(() => {
    const handlePointerDown = (event: PointerEvent) => {
      if (rootRef.current?.contains(event.target as Node)) return;
      onClose();
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") onClose();
    };
    const handleWindowChange = () => onClose();

    document.addEventListener("pointerdown", handlePointerDown);
    document.addEventListener("keydown", handleKeyDown);
    window.addEventListener("blur", handleWindowChange);
    window.addEventListener("resize", handleWindowChange);
    window.addEventListener("scroll", handleWindowChange, true);

    return () => {
      document.removeEventListener("pointerdown", handlePointerDown);
      document.removeEventListener("keydown", handleKeyDown);
      window.removeEventListener("blur", handleWindowChange);
      window.removeEventListener("resize", handleWindowChange);
      window.removeEventListener("scroll", handleWindowChange, true);
    };
  }, [onClose]);

  if (typeof document === "undefined") {
    return null;
  }

  return createPortal(
    <div
      ref={rootRef}
      data-testid="grid-context-menu"
      role="menu"
      aria-label={t("contextMenu.cellActions")}
      onPointerDown={(event) => event.stopPropagation()}
      onMouseDown={(event) => event.stopPropagation()}
      className="fixed z-[70] min-w-[188px] rounded-md border border-gray-300 bg-white p-1 shadow-[0_10px_32px_rgba(15,23,42,0.18)]"
      style={{
        left: `${position.left}px`,
        top: `${position.top}px`,
        width: `${MENU_WIDTH}px`,
      }}
    >
      <button
        type="button"
        data-testid="grid-context-menu-cut"
        role="menuitem"
        className="flex w-full items-center rounded px-2 py-1.5 text-left text-[13px] text-gray-700 hover:bg-gray-100"
        onClick={() => {
          onCut();
          onClose();
        }}
      >
        {t("toolbar.cut")}
      </button>
      <button
        type="button"
        data-testid="grid-context-menu-copy"
        role="menuitem"
        className="flex w-full items-center rounded px-2 py-1.5 text-left text-[13px] text-gray-700 hover:bg-gray-100"
        onClick={() => {
          onCopy();
          onClose();
        }}
      >
        {t("toolbar.copy")}
      </button>
      <button
        type="button"
        data-testid="grid-context-menu-paste"
        role="menuitem"
        className="flex w-full items-center rounded px-2 py-1.5 text-left text-[13px] text-gray-700 hover:bg-gray-100"
        onClick={() => {
          onPaste();
          onClose();
        }}
      >
        {t("toolbar.paste")}
      </button>
      <div className="my-1 h-px bg-gray-200" />
      <div
        ref={pasteSpecialRef}
        className="relative"
        onMouseEnter={() => {
          if (!canPasteSpecial) return;
          setSubmenuOpen(true);
        }}
        onMouseLeave={() => setSubmenuOpen(false)}
        onFocusCapture={() => {
          if (!canPasteSpecial) return;
          setSubmenuOpen(true);
        }}
        onBlurCapture={(event) => {
          if (event.currentTarget.contains(event.relatedTarget as Node | null)) return;
          setSubmenuOpen(false);
        }}
      >
        <button
          type="button"
          data-testid="grid-context-menu-paste-special-trigger"
          role="menuitem"
          aria-haspopup="true"
          aria-expanded={submenuOpen}
          disabled={!canPasteSpecial}
          className={`flex w-full items-center justify-between rounded px-2 py-1.5 text-left text-[13px] ${
            canPasteSpecial
              ? submenuOpen
                ? "bg-gray-100 text-gray-700"
                : "text-gray-700 hover:bg-gray-100"
              : "cursor-not-allowed text-gray-400"
          }`}
          onKeyDown={(event) => {
            if (!canPasteSpecial) return;
            if (event.key === "ArrowRight" || event.key === "Enter" || event.key === " ") {
              event.preventDefault();
              setSubmenuOpen(true);
            }
            if (event.key === "ArrowLeft") {
              event.preventDefault();
              setSubmenuOpen(false);
            }
          }}
        >
          <span>{t("toolbar.pasteSpecial")}</span>
          <ChevronRightIcon className="text-gray-400" />
        </button>
        {submenuOpen && canPasteSpecial ? (
          <div
            ref={submenuRef}
            data-testid="grid-context-menu-paste-special"
            role="menu"
            aria-label={t("toolbar.pasteSpecialOptions")}
            className="absolute z-[71] rounded-md border border-gray-300 bg-white p-1 shadow-[0_10px_32px_rgba(15,23,42,0.18)]"
            style={{
              left: `${submenuPosition.left}px`,
              top: `${submenuPosition.top}px`,
              width: `${SUBMENU_WIDTH}px`,
            }}
          >
            {getPasteSpecialModes().map((mode) => (
              <button
                key={mode}
                type="button"
                data-testid={`grid-context-menu-paste-special-${mode}`}
                role="menuitem"
                className="flex w-full items-center rounded px-3 py-1.5 text-left text-[12px] text-gray-700 hover:bg-gray-100"
                onClick={() => {
                  onPasteSpecial(mode);
                  onClose();
                }}
              >
                {getPasteSpecialLabel(mode)}
              </button>
            ))}
          </div>
        ) : null}
      </div>
    </div>,
    document.body,
  );
}
