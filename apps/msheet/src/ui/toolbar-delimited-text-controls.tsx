import {ToolbarFloatingContent} from "./WorkbookToolbar";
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
import type {getUiStrings} from "./ui-messages";
import {
  getMenuItemClass,
  handleMenuKeyboardNavigation,
  MENU_SURFACE_CLASS,
  MenuSeparator,
} from "./menu-primitives";

interface DelimitedTextToolbarControlsProps {
  commands: readonly {id: string; enabled: boolean; run: () => void}[];
  t: ReturnType<typeof getUiStrings>["t"];
  disabled: boolean;
  importError: string | null;
}

export function DelimitedTextToolbarControls({
  commands,
  disabled,
  importError,
  t,
}: DelimitedTextToolbarControlsProps) {
  const rootRef = useRef<HTMLDivElement | null>(null);
  const menuId = useId();
  const [open, setOpen] = useState(false);

  useDismissibleMenu(open, rootRef, setOpen);

  useEffect(() => {
    if (disabled) {
      setOpen(false);
    }
  }, [disabled]);

  const runCommand = (id: string) => {
    const command = commands.find(command => command.id === id);
    if (disabled || !command?.enabled) return;
    command.run();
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
            data-command-id="file-import-delimited"
            data-testid="delimited-text-import"
            className={getMenuItemClass()}
            onClick={() => runCommand("file-import-delimited")}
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
            data-command-id="file-export-csv"
            data-testid="delimited-text-export-csv"
            className={getMenuItemClass()}
            onClick={() => runCommand("file-export-csv")}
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
            data-command-id="file-export-tsv"
            data-testid="delimited-text-export-tsv"
            className={getMenuItemClass()}
            onClick={() => runCommand("file-export-tsv")}
          >
            <span className="flex h-5 w-5 shrink-0 items-center justify-center text-gray-500">
              <DelimitedTextExportIcon />
            </span>
            <span className="min-w-0 flex-1">{t("toolbar.exportTsv")}</span>
          </button>
        </div>
      ) : null}
      {importError ? (
        <ToolbarFloatingContent><span
          role="alert"
          className="ml-1 max-w-[150px] truncate text-[11px] text-red-600"
          data-testid="delimited-text-import-error"
          title={importError}
        >
          {importError}
        </span></ToolbarFloatingContent>
      ) : null}
    </div>
  );
}
