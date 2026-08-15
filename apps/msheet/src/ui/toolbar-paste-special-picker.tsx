import {
  useEffect,
  useId,
  useRef,
  useState,
} from "react";
import type { SpreadsheetPasteSpecialMode } from "./spreadsheet-ui-session";
import {
  ChevronDownIcon,
  PasteIcon,
} from "./icons";
import { useUiStrings } from "./ui-i18n";
import { useDismissibleMenu } from "./toolbar-primitives";
import {
  getMenuItemClass,
  handleMenuKeyboardNavigation,
  MENU_SURFACE_CLASS,
} from "./menu-primitives";

const PASTE_SPECIAL_OPTIONS: Array<{
  value: SpreadsheetPasteSpecialMode;
}> = [
  { value: "values" },
  { value: "formats" },
  { value: "formula" },
  { value: "validation" },
  { value: "column-width" },
];

interface PasteSpecialPickerProps {
  disabled: boolean;
  canPasteSpecial: boolean;
  onPaste: () => void;
  onPasteSpecial: (mode: SpreadsheetPasteSpecialMode) => void;
}

export function PasteSpecialPicker({
  disabled,
  canPasteSpecial,
  onPaste,
  onPasteSpecial,
}: PasteSpecialPickerProps) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuId = useId();
  const getPasteSpecialLabel = (mode: SpreadsheetPasteSpecialMode) => {
    switch (mode) {
      case "values":
        return t("toolbar.pasteSpecial.values");
      case "formats":
        return t("toolbar.pasteSpecial.formats");
      case "formula":
        return t("toolbar.pasteSpecial.formulas");
      case "validation":
        return t("toolbar.pasteSpecial.validation");
      case "column-width":
        return t("toolbar.pasteSpecial.columnWidths");
    }
  };
  const pasteTitle = disabled
    ? t("toolbar.pasteUnavailableWhileEditing")
    : t("toolbar.paste");
  const specialTitle = disabled
    ? t("toolbar.pasteSpecialUnavailableWhileEditing")
    : canPasteSpecial
      ? t("toolbar.pasteSpecial")
      : t("toolbar.pasteSpecialRequiresCopiedSelection");
  useDismissibleMenu(open, rootRef, setOpen);

  useEffect(() => {
    if (!canPasteSpecial || disabled) {
      setOpen(false);
    }
  }, [canPasteSpecial, disabled]);

  return (
    <div ref={rootRef} className="relative flex rounded-md border border-gray-300 bg-white">
      <button
        type="button"
        data-command-id="paste"
        className={`px-2 py-1 h-[26px] min-w-[32px] flex items-center justify-center ${
          disabled
            ? "text-gray-400 cursor-not-allowed"
            : "text-gray-700 hover:bg-gray-100 active:bg-gray-200"
        }`}
        onClick={onPaste}
        title={pasteTitle}
        aria-label={pasteTitle}
        disabled={disabled}
      >
        <PasteIcon />
      </button>
      <button
        type="button"
        className={`px-2 py-1 text-[13px] h-[26px] flex items-center justify-center border-l border-gray-300 ${
          disabled || !canPasteSpecial
            ? "text-gray-400 cursor-not-allowed"
            : "text-gray-700 hover:bg-gray-100 active:bg-gray-200"
        }`}
        onClick={() => {
          if (disabled || !canPasteSpecial) return;
          setOpen((value) => !value);
        }}
        title={specialTitle}
        aria-label={specialTitle}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
        disabled={disabled || !canPasteSpecial}
      >
        <ChevronDownIcon />
      </button>
      {open ? (
        <div
          id={menuId}
          role="menu"
          aria-label={t("toolbar.pasteSpecialOptions")}
          className={`absolute left-0 top-full z-40 mt-1 w-[190px] ${MENU_SURFACE_CLASS}`}
          onKeyDown={handleMenuKeyboardNavigation}
        >
          {PASTE_SPECIAL_OPTIONS.map((option) => (
            <button
              key={option.value}
              type="button"
              data-command-id={`paste-special-${option.value}`}
              role="menuitem"
              aria-label={getPasteSpecialLabel(option.value)}
              className={getMenuItemClass()}
              onClick={() => {
                onPasteSpecial(option.value);
                setOpen(false);
              }}
            >
              {getPasteSpecialLabel(option.value)}
            </button>
          ))}
        </div>
      ) : null}
    </div>
  );
}
