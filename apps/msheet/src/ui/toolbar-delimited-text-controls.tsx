import {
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
  DelimitedTextExportIcon,
  DelimitedTextImportIcon,
} from "./icons";
import { ToolButton } from "./toolbar-primitives";
import { useDelimitedTextActions } from "./use-delimited-text-model";
import { useUiStrings } from "./ui-i18n";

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
  const actions = useDelimitedTextActions();
  const [importError, setImportError] = useState<string | null>(null);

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
      })
      .catch((error: unknown) => {
        setImportError(
          error instanceof DelimitedTextParseError
            ? t("toolbar.importDelimitedTextInvalid")
            : t("toolbar.importDelimitedTextError"),
        );
      });
  };

  const exportFile = (kind: DelimitedTextKind) => {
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
  };

  return (
    <div className="flex items-center gap-1">
      <input
        ref={fileInputRef}
        type="file"
        accept=".csv,.tsv,text/csv,text/tab-separated-values"
        className="hidden"
        onChange={handleFileInputChange}
        data-testid="delimited-text-file-input"
      />
      <ToolButton
        title={t("toolbar.importDelimitedText")}
        onClick={() => fileInputRef.current?.click()}
        disabled={disabled}
      >
        <DelimitedTextImportIcon />
      </ToolButton>
      <ToolButton
        title={t("toolbar.exportCsv")}
        onClick={() => exportFile("csv")}
        disabled={disabled}
        className="gap-1 px-1.5"
      >
        <DelimitedTextExportIcon />
        <span aria-hidden="true" className="text-[10px] font-medium leading-none">CSV</span>
      </ToolButton>
      <ToolButton
        title={t("toolbar.exportTsv")}
        onClick={() => exportFile("tsv")}
        disabled={disabled}
        className="gap-1 px-1.5"
      >
        <DelimitedTextExportIcon />
        <span aria-hidden="true" className="text-[10px] font-medium leading-none">TSV</span>
      </ToolButton>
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
