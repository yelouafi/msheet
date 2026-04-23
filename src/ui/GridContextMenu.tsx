import { useEffect, useLayoutEffect, useRef, useState } from "react";
import { createPortal } from "react-dom";
import type { SpreadsheetPasteSpecialMode } from "../engine/SpreadsheetEngine";
import { useUiStrings } from "./ui-i18n";

const MENU_WIDTH = 188;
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
  const [submenuOpen, setSubmenuOpen] = useState(false);
  const [position, setPosition] = useState({ left: x, top: y });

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
  }, [submenuOpen, x, y]);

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
      <button
        type="button"
        data-testid="grid-context-menu-paste-special-trigger"
        role="menuitem"
        aria-haspopup="true"
        aria-expanded={submenuOpen}
        disabled={!canPasteSpecial}
        className={`flex w-full items-center justify-between rounded px-2 py-1.5 text-left text-[13px] ${
          canPasteSpecial
            ? "text-gray-700 hover:bg-gray-100"
            : "cursor-not-allowed text-gray-400"
        }`}
        onClick={() => {
          if (!canPasteSpecial) return;
          setSubmenuOpen((value) => !value);
        }}
      >
        <span>{t("toolbar.pasteSpecial")}</span>
        <span aria-hidden="true" className="text-[11px] text-gray-400">▸</span>
      </button>
      {submenuOpen && canPasteSpecial ? (
        <div
          data-testid="grid-context-menu-paste-special"
          role="group"
          aria-label={t("toolbar.pasteSpecialOptions")}
          className="mt-1 border-t border-gray-200 pt-1"
        >
          {getPasteSpecialModes().map((mode) => (
            <button
              key={mode}
              type="button"
              data-testid={`grid-context-menu-paste-special-${mode}`}
              role="menuitem"
              className="flex w-full items-center rounded px-4 py-1.5 text-left text-[12px] text-gray-700 hover:bg-gray-100"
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
    </div>,
    document.body,
  );
}
