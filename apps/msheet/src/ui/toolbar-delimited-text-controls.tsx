import {
  useEffect,
  useId,
  useRef,
  useState,
} from "react";
import {
  ChevronDownIcon,
  DelimitedTextExportIcon,
  DelimitedTextImportIcon,
} from "./icons";
import { useDismissibleMenu } from "./toolbar-primitives";
import { useUiStrings } from "./ui-i18n";
import type { DelimitedTextFileCommands } from "./use-delimited-text-file-commands";
import {
  getMenuItemClass,
  handleMenuKeyboardNavigation,
  MENU_SURFACE_CLASS,
  MenuSeparator,
} from "./menu-primitives";

interface DelimitedTextToolbarControlsProps {
  commands: DelimitedTextFileCommands;
  disabled: boolean;
}

export function DelimitedTextToolbarControls({
  commands,
  disabled,
}: DelimitedTextToolbarControlsProps) {
  const { t } = useUiStrings();
  const rootRef = useRef<HTMLDivElement | null>(null);
  const menuId = useId();
  const [open, setOpen] = useState(false);

  useDismissibleMenu(open, rootRef, setOpen);

  useEffect(() => {
    if (disabled) {
      setOpen(false);
    }
  }, [disabled]);

  const openFilePicker = () => {
    if (disabled) return;
    commands.openFilePicker();
    setOpen(false);
  };

  const exportFile = (kind: "csv" | "tsv") => {
    if (disabled) return;
    commands.exportFile(kind);
    setOpen(false);
  };

  return (
    <div ref={rootRef} className="relative flex items-center gap-1">
      <button
        type="button"
        title={t("toolbar.delimitedText")}
        aria-label={t("toolbar.delimitedText")}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
        data-testid="delimited-text-menu-button"
        disabled={disabled}
        className={`flex h-[26px] min-w-[34px] items-center justify-center gap-1 rounded px-2 py-1 text-[13px] ${
          disabled
            ? "cursor-not-allowed text-gray-400"
            : open
              ? "bg-gray-200 text-gray-700"
              : "text-gray-700 hover:bg-gray-200 active:bg-gray-300"
        }`}
        onClick={() => {
          if (disabled) return;
          setOpen((value) => !value);
        }}
      >
        <DelimitedTextImportIcon />
        <ChevronDownIcon />
      </button>
      {open ? (
        <div
          id={menuId}
          role="menu"
          aria-label={t("toolbar.delimitedTextOptions")}
          className={`absolute left-0 top-full z-40 mt-1 w-[210px] ${MENU_SURFACE_CLASS}`}
          data-testid="delimited-text-menu"
          onKeyDown={handleMenuKeyboardNavigation}
        >
          <button
            type="button"
            role="menuitem"
            aria-label={t("toolbar.importDelimitedText")}
            data-testid="delimited-text-import"
            className={getMenuItemClass()}
            onClick={openFilePicker}
          >
            <span className="flex h-5 w-5 shrink-0 items-center justify-center text-gray-500">
              <DelimitedTextImportIcon />
            </span>
            <span className="min-w-0 flex-1">{t("toolbar.importDelimitedText")}</span>
          </button>
          <MenuSeparator />
          <button
            type="button"
            role="menuitem"
            aria-label={t("toolbar.exportCsv")}
            data-testid="delimited-text-export-csv"
            className={getMenuItemClass()}
            onClick={() => exportFile("csv")}
          >
            <span className="flex h-5 w-5 shrink-0 items-center justify-center text-gray-500">
              <DelimitedTextExportIcon />
            </span>
            <span className="min-w-0 flex-1">{t("toolbar.exportCsv")}</span>
          </button>
          <button
            type="button"
            role="menuitem"
            aria-label={t("toolbar.exportTsv")}
            data-testid="delimited-text-export-tsv"
            className={getMenuItemClass()}
            onClick={() => exportFile("tsv")}
          >
            <span className="flex h-5 w-5 shrink-0 items-center justify-center text-gray-500">
              <DelimitedTextExportIcon />
            </span>
            <span className="min-w-0 flex-1">{t("toolbar.exportTsv")}</span>
          </button>
        </div>
      ) : null}
      {commands.importError ? (
        <span
          role="alert"
          className="ml-1 max-w-[150px] truncate text-[11px] text-red-600"
          data-testid="delimited-text-import-error"
          title={commands.importError}
        >
          {commands.importError}
        </span>
      ) : null}
    </div>
  );
}
