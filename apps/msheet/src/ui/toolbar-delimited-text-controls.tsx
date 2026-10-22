import {ToolbarFloatingContent} from "./WorkbookToolbar";
import {
  useCallback,
  useEffect,
  useRef,
  useState,
} from "react";
import {
  ChevronDownIcon,
  DelimitedTextExportIcon,
  DelimitedTextImportIcon,
} from "./icons";
import type {getUiStrings} from "./ui-messages";
import { MenuItem, MenuSeparator } from "./kit/Menu";
import { PopoverMenu } from "./kit/PopoverMenu";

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
  const triggerRef = useRef<HTMLButtonElement | null>(null);
  const [open, setOpen] = useState(false);
  const close = useCallback(() => setOpen(false), []);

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
    <div className="relative flex items-center gap-1">
      <button
        ref={triggerRef}
        type="button"
        title={t("toolbar.delimitedText")}
        aria-label={t("toolbar.delimitedText")}
        aria-haspopup="menu"
        aria-expanded={open}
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
      <PopoverMenu open={open} anchorRef={triggerRef} onClose={close} label={t("toolbar.delimitedTextOptions")} testId="delimited-text-menu" popoverClassName="w-52">
        <MenuItem aria-label={t("toolbar.importDelimitedText")} data-command-id="file-import-delimited" testId="delimited-text-import"
          icon={<DelimitedTextImportIcon />} onClick={() => runCommand("file-import-delimited")}>
          <span className="min-w-0 flex-1">{t("toolbar.importDelimitedText")}</span>
        </MenuItem>
        <MenuSeparator />
        <MenuItem aria-label={t("toolbar.exportCsv")} data-command-id="file-export-csv" testId="delimited-text-export-csv"
          icon={<DelimitedTextExportIcon />} onClick={() => runCommand("file-export-csv")}>
          <span className="min-w-0 flex-1">{t("toolbar.exportCsv")}</span>
        </MenuItem>
        <MenuItem aria-label={t("toolbar.exportTsv")} data-command-id="file-export-tsv" testId="delimited-text-export-tsv"
          icon={<DelimitedTextExportIcon />} onClick={() => runCommand("file-export-tsv")}>
          <span className="min-w-0 flex-1">{t("toolbar.exportTsv")}</span>
        </MenuItem>
      </PopoverMenu>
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
