import {
  useEffect,
  useId,
  useRef,
  useState,
  type ChangeEvent,
} from "react";
import {
  DelimitedTextParseError,
  parseDelimitedText,
  type DelimitedTextDelimiter,
} from "./spreadsheet-ui-session";
import {
  ChevronDownIcon,
  DelimitedTextExportIcon,
  DelimitedTextImportIcon,
} from "./icons";
import { useDismissibleMenu } from "./toolbar-primitives";
import { useDelimitedTextActions } from "./use-delimited-text-model";
import { useUiStrings } from "./ui-i18n";
import { publishUiFeedback } from "../ui-feedback";
import {
  getMenuItemClass,
  handleMenuKeyboardNavigation,
  MENU_SURFACE_CLASS,
  MenuSeparator,
} from "./menu-primitives";

interface DelimitedTextToolbarControlsProps {
  disabled: boolean;
}

type DelimitedTextKind = "csv" | "tsv";

function getDelimitedTextKind(file: File): DelimitedTextKind {
  const lowerName = file.name.toLowerCase();
  if (
    lowerName.endsWith(".tsv")
    || file.type === "text/tab-separated-values"
  ) {
    return "tsv";
  }
  return "csv";
}

function getDelimiterForKind(kind: DelimitedTextKind): DelimitedTextDelimiter {
  return kind === "tsv" ? "\t" : ",";
}

function getImportedSheetName(fileName: string): string {
  const baseName = (fileName.split(/[\\/]/).pop() ?? fileName)
    .replace(/\.(csv|tsv)$/i, "")
    .trim();
  return baseName || "Imported";
}

function sanitizeDownloadFileName(name: string): string {
  const sanitized = name
    .replace(/[<>:"/\\|?*\u0000-\u001f]/g, "_")
    .trim();
  return sanitized || "Sheet";
}

function downloadDelimitedText(
  fileName: string,
  text: string,
  type: string,
): void {
  const url = URL.createObjectURL(new Blob([text], { type }));
  const link = document.createElement("a");
  link.href = url;
  link.download = fileName;
  link.style.display = "none";
  document.body.appendChild(link);
  link.click();
  link.remove();
  URL.revokeObjectURL(url);
}

export function DelimitedTextToolbarControls({
  disabled,
}: DelimitedTextToolbarControlsProps) {
  const { t } = useUiStrings();
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const rootRef = useRef<HTMLDivElement | null>(null);
  const actions = useDelimitedTextActions();
  const menuId = useId();
  const [open, setOpen] = useState(false);
  const [importError, setImportError] = useState<string | null>(null);

  useDismissibleMenu(open, rootRef, setOpen);

  useEffect(() => {
    if (disabled) {
      setOpen(false);
    }
  }, [disabled]);

  const importFile = async (file: File) => {
    const kind = getDelimitedTextKind(file);
    const text = await file.text();
    const rows = parseDelimitedText(text, { delimiter: getDelimiterForKind(kind) });
    actions.importRows(getImportedSheetName(file.name), rows);
  };

  const handleFileInputChange = (event: ChangeEvent<HTMLInputElement>) => {
    const file = event.currentTarget.files?.[0] ?? null;
    event.currentTarget.value = "";
    if (!file) return;

    importFile(file)
      .then(() => {
        setImportError(null);
        publishUiFeedback({ code: "imported", detail: file.name });
      })
      .catch((error: unknown) => {
        setImportError(
          error instanceof DelimitedTextParseError
            ? t("toolbar.importDelimitedTextInvalid")
            : t("toolbar.importDelimitedTextError"),
        );
        publishUiFeedback({ code: "importFailed" });
      });
  };

  const openFilePicker = () => {
    if (disabled) return;
    fileInputRef.current?.click();
    setOpen(false);
  };

  const exportFile = (kind: DelimitedTextKind) => {
    if (disabled) return;
    const delimiter = getDelimiterForKind(kind);
    const result = actions.exportActiveSheet(delimiter);
    const extension = kind;
    downloadDelimitedText(
      `${sanitizeDownloadFileName(result.sheetName)}.${extension}`,
      result.text,
      kind === "csv"
        ? "text/csv;charset=utf-8"
        : "text/tab-separated-values;charset=utf-8",
    );
    setImportError(null);
    setOpen(false);
    publishUiFeedback({ code: "exported", detail: result.sheetName });
  };

  return (
    <div ref={rootRef} className="relative flex items-center gap-1">
      <input
        ref={fileInputRef}
        type="file"
        accept=".csv,.tsv,text/csv,text/tab-separated-values"
        className="hidden"
        onChange={handleFileInputChange}
        data-testid="delimited-text-file-input"
      />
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
      {importError ? (
        <span
          role="alert"
          className="ml-1 max-w-[150px] truncate text-[11px] text-red-600"
          data-testid="delimited-text-import-error"
          title={importError}
        >
          {importError}
        </span>
      ) : null}
    </div>
  );
}
