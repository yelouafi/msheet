import type {
  SpreadsheetPivotTableCommand,
  SpreadsheetPivotTableReportLayoutReadModel,
} from "./spreadsheet-ui-session";
import { useUiStrings } from "./ui-i18n";

export function PivotTableReportLayoutControl({
  reportLayout,
  onCommand,
}: {
  reportLayout: SpreadsheetPivotTableReportLayoutReadModel;
  onCommand(command: SpreadsheetPivotTableCommand): void;
}) {
  const { t } = useUiStrings();
  return (
    <section
      data-testid="pivot-report-layout"
      className="flex shrink-0 items-center gap-2 rounded-md border border-gray-200 bg-gray-50/70 px-2 py-1.5"
    >
      <label
        htmlFor="pivot-report-layout-mode"
        className="shrink-0 text-[11px] font-semibold text-gray-600"
      >
        {t("pivotTable.reportLayout")}
      </label>
      <select
        id="pivot-report-layout-mode"
        data-testid="pivot-report-layout-mode"
        value={reportLayout.layout}
        aria-label={t("pivotTable.reportLayout")}
        className="h-7 min-w-0 flex-1 rounded border border-gray-200 bg-white px-2 text-[11px] text-gray-700 outline-none focus:border-green-600"
        onChange={(event) => {
          const option = reportLayout.options.find(
            (candidate) => candidate.layout === event.currentTarget.value,
          );
          if (option) onCommand(option.command);
        }}
      >
        {reportLayout.options.map((option) => (
          <option key={option.layout} value={option.layout}>
            {t(`pivotTable.reportLayout.${option.layout}`)}
          </option>
        ))}
      </select>
    </section>
  );
}
