import { useStatusBarModel } from "./use-status-bar-model";
import { useUiStrings } from "./ui-i18n";

function formatStatusNumber(value: number): string {
  return new Intl.NumberFormat(undefined, {
    maximumFractionDigits: 10,
  }).format(value);
}

export function StatusBar() {
  const { t } = useUiStrings();
  const model = useStatusBarModel();
  const selection = model.selection;

  return (
    <div
      className="flex h-6 shrink-0 items-center justify-between border-t border-gray-200 bg-gray-50 px-3 text-[11px] text-gray-600"
      data-testid="status-bar"
      role="status"
      aria-live="polite"
    >
      <span className="font-medium text-gray-500">
        {model.mode === "edit" ? t("status.edit") : t("status.ready")}
      </span>
      {selection ? (
        <div className="flex items-center gap-4 tabular-nums">
          <span>{t("status.count")}: {selection.count}</span>
          {selection.numericCount > 0 && selection.average !== null && selection.sum !== null ? (
            <>
              <span>{t("status.average")}: {formatStatusNumber(selection.average)}</span>
              <span>{t("status.sum")}: {formatStatusNumber(selection.sum)}</span>
            </>
          ) : null}
        </div>
      ) : null}
    </div>
  );
}
