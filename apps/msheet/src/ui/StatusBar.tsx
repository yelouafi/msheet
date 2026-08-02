import { useStatusBarModel } from "./use-status-bar-model";
import { useUiStrings } from "./ui-i18n";
import {
  MAX_SPREADSHEET_ZOOM,
  MIN_SPREADSHEET_ZOOM,
  stepSpreadsheetZoom,
} from "./spreadsheet-zoom";

function formatStatusNumber(value: number): string {
  return new Intl.NumberFormat(undefined, {
    maximumFractionDigits: 10,
  }).format(value);
}

interface StatusBarProps {
  onZoomChange: (zoom: number) => void;
  zoom: number;
}

export function StatusBar({ onZoomChange, zoom }: StatusBarProps) {
  const { t } = useUiStrings();
  const model = useStatusBarModel();
  const selection = model.selection;

  return (
    <div
      className="flex h-7 shrink-0 items-center justify-between gap-3 border-t border-gray-200 bg-gray-50 px-3 text-[11px] text-gray-600"
      data-testid="status-bar"
    >
      <span className="shrink-0 font-medium text-gray-500" role="status" aria-live="polite">
        {model.mode === "edit" ? t("status.edit") : t("status.ready")}
      </span>
      <div className="ml-auto flex min-w-0 items-center gap-3">
        {selection ? (
          <div className="hidden items-center gap-4 tabular-nums sm:flex">
            <span>{t("status.count")}: {selection.count}</span>
            {selection.numericCount > 0 && selection.average !== null && selection.sum !== null ? (
              <>
                <span className="hidden md:inline">{t("status.average")}: {formatStatusNumber(selection.average)}</span>
                <span>{t("status.sum")}: {formatStatusNumber(selection.sum)}</span>
              </>
            ) : null}
          </div>
        ) : null}
        <div
          className="flex shrink-0 items-center gap-0.5 border-l border-gray-300 pl-2"
          aria-label={t("status.zoomControls")}
          role="group"
        >
          <button
            type="button"
            className="flex h-5 w-5 items-center justify-center rounded text-[15px] leading-none text-gray-600 hover:bg-gray-200 disabled:text-gray-300"
            aria-label={t("status.zoomOut")}
            disabled={zoom <= MIN_SPREADSHEET_ZOOM}
            onClick={() => onZoomChange(stepSpreadsheetZoom(zoom, -1))}
          >
            −
          </button>
          <button
            type="button"
            className="min-w-[44px] rounded px-1 py-0.5 text-center tabular-nums hover:bg-gray-200"
            aria-label={t("status.resetZoom")}
            title={t("status.resetZoom")}
            onClick={() => onZoomChange(100)}
          >
            {zoom}%
          </button>
          <input
            type="range"
            className="hidden h-1 w-20 accent-blue-600 lg:block"
            aria-label={t("status.zoomSlider")}
            min={MIN_SPREADSHEET_ZOOM}
            max={MAX_SPREADSHEET_ZOOM}
            step={10}
            value={zoom}
            onChange={(event) => onZoomChange(Number(event.target.value))}
          />
          <button
            type="button"
            className="flex h-5 w-5 items-center justify-center rounded text-[15px] leading-none text-gray-600 hover:bg-gray-200 disabled:text-gray-300"
            aria-label={t("status.zoomIn")}
            disabled={zoom >= MAX_SPREADSHEET_ZOOM}
            onClick={() => onZoomChange(stepSpreadsheetZoom(zoom, 1))}
          >
            +
          </button>
        </div>
      </div>
    </div>
  );
}
