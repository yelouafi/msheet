import type {
  SpreadsheetPivotTableCommand,
  SpreadsheetPivotTableGrandTotalsReadModel,
} from "./spreadsheet-ui-session";
import { useUiStrings } from "./ui-i18n";

export function PivotTableGrandTotalsControl({
  grandTotals,
  onCommand,
}: {
  grandTotals: SpreadsheetPivotTableGrandTotalsReadModel;
  onCommand(command: SpreadsheetPivotTableCommand): void;
}) {
  const { t } = useUiStrings();
  return (
    <section
      data-testid="pivot-grand-totals"
      className="flex shrink-0 items-center gap-2 rounded-md border border-gray-200 bg-gray-50/70 px-2 py-1.5"
    >
      <label
        htmlFor="pivot-grand-total-mode"
        className="shrink-0 text-[11px] font-semibold text-gray-600"
      >
        {t("pivotTable.grandTotals")}
      </label>
      <select
        id="pivot-grand-total-mode"
        data-testid="pivot-grand-total-mode"
        value={grandTotals.mode}
        aria-label={t("pivotTable.grandTotals")}
        className="h-7 min-w-0 flex-1 rounded border border-gray-200 bg-white px-2 text-[11px] text-gray-700 outline-none focus:border-green-600"
        onChange={(event) => {
          const option = grandTotals.options.find(
            (candidate) => candidate.mode === event.currentTarget.value,
          );
          if (option) onCommand(option.command);
        }}
      >
        {grandTotals.options.map((option) => (
          <option key={option.mode} value={option.mode}>
            {t(`pivotTable.grandTotals.${option.mode}`)}
          </option>
        ))}
      </select>
    </section>
  );
}
