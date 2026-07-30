import type {
  SpreadsheetPivotTableCommand,
  SpreadsheetPivotTableItemLabelsReadModel,
  SpreadsheetPivotTableReportLayoutReadModel,
} from "./spreadsheet-ui-session";
import { useUiStrings } from "./ui-i18n";

export function PivotTableReportLayoutControl({
  itemLabels,
  reportLayout,
  onCommand,
}: {
  itemLabels: SpreadsheetPivotTableItemLabelsReadModel;
  reportLayout: SpreadsheetPivotTableReportLayoutReadModel;
  onCommand(command: SpreadsheetPivotTableCommand): void;
}) {
  const { t } = useUiStrings();
  return (
    <section
      data-testid="pivot-report-layout"
      className="grid shrink-0 grid-cols-[auto_minmax(0,1fr)] items-center gap-x-2 gap-y-1.5 rounded-md border border-gray-200 bg-gray-50/70 px-2 py-1.5"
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
      <label
        htmlFor="pivot-repeat-item-labels-mode"
        className="shrink-0 text-[11px] font-semibold text-gray-600"
      >
        {t("pivotTable.itemLabels")}
      </label>
      <select
        id="pivot-repeat-item-labels-mode"
        data-testid="pivot-repeat-item-labels-mode"
        value={itemLabels.repeat ? "repeat" : "doNotRepeat"}
        aria-label={t("pivotTable.itemLabels")}
        disabled={!itemLabels.isEffective}
        className="h-7 min-w-0 flex-1 rounded border border-gray-200 bg-white px-2 text-[11px] text-gray-700 outline-none focus:border-green-600 disabled:bg-gray-100 disabled:text-gray-400"
        onChange={(event) => {
          const repeat = event.currentTarget.value === "repeat";
          const option = itemLabels.options.find(
            (candidate) => candidate.repeat === repeat,
          );
          if (option) onCommand(option.command);
        }}
      >
        {itemLabels.options.map((option) => (
          <option
            key={option.repeat ? "repeat" : "doNotRepeat"}
            value={option.repeat ? "repeat" : "doNotRepeat"}
          >
            {t(
              option.repeat
                ? "pivotTable.itemLabels.repeat"
                : "pivotTable.itemLabels.doNotRepeat",
            )}
          </option>
        ))}
      </select>
    </section>
  );
}
