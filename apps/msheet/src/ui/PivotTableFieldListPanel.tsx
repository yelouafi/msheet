import type {
  SpreadsheetPivotTableFieldAreaItemReadModel,
} from "./spreadsheet-ui-session";
import { usePivotTableFieldListModel } from "./use-pivot-table-model";
import { useUiStrings } from "./ui-i18n";

function FieldArea({
  label,
  items,
}: {
  label: string;
  items: readonly SpreadsheetPivotTableFieldAreaItemReadModel[];
}) {
  const { t } = useUiStrings();
  return (
    <section>
      <h3 className="text-[11px] font-semibold uppercase tracking-wide text-gray-500">
        {label}
      </h3>
      <div className="mt-1 min-h-[44px] rounded-lg border border-dashed border-gray-300 bg-gray-50/70 p-1.5">
        {items.length > 0 ? (
          <div className="space-y-1">
            {items.map((item) => (
              <div
                key={item.id}
                className="rounded-md border border-gray-200 bg-white px-2.5 py-1.5 text-[12px] text-gray-800 shadow-sm"
              >
                {item.label}
              </div>
            ))}
          </div>
        ) : (
          <p className="px-1 py-1.5 text-[11px] text-gray-400">
            {t("pivotTable.noFields")}
          </p>
        )}
      </div>
    </section>
  );
}

export function PivotTableFieldListPanel() {
  const { t } = useUiStrings();
  const viewModel = usePivotTableFieldListModel();
  if (!viewModel) return null;

  return (
    <aside
      role="complementary"
      aria-label={t("pivotTable.fieldListTitle")}
      data-testid="pivot-table-field-list"
      className="flex w-[300px] shrink-0 flex-col border-l border-gray-300 bg-white"
    >
      <div className="border-b border-gray-200 px-4 py-3">
        <h2 className="text-[15px] font-semibold text-gray-900">
          {viewModel.name}
        </h2>
        <p className="mt-0.5 truncate text-[11px] text-gray-500">
          {viewModel.sourceLabel}
        </p>
      </div>

      <div className="flex-1 space-y-5 overflow-y-auto p-4">
        <section>
          <h3 className="text-[11px] font-semibold uppercase tracking-wide text-gray-500">
            {t("pivotTable.availableFields")}
          </h3>
          <div className="mt-1.5 space-y-1">
            {viewModel.fields.map((field) => (
              <div
                key={field.id}
                className="flex items-center gap-2 rounded-md px-2 py-1.5 text-[12px] text-gray-800 hover:bg-gray-50"
              >
                <span
                  className={`flex h-4 w-4 items-center justify-center rounded text-[9px] font-semibold ${
                    field.isNumeric
                      ? "bg-blue-50 text-blue-700"
                      : "bg-gray-100 text-gray-600"
                  }`}
                >
                  {field.isNumeric ? "#" : "Aa"}
                </span>
                <span className="truncate">{field.name}</span>
              </div>
            ))}
          </div>
        </section>

        <div className="grid grid-cols-2 gap-3">
          <FieldArea
            label={t("pivotTable.area.filters")}
            items={viewModel.areas.filters}
          />
          <FieldArea
            label={t("pivotTable.area.columns")}
            items={viewModel.areas.columns}
          />
          <FieldArea
            label={t("pivotTable.area.rows")}
            items={viewModel.areas.rows}
          />
          <FieldArea
            label={t("pivotTable.area.values")}
            items={viewModel.areas.values}
          />
        </div>
      </div>
    </aside>
  );
}
