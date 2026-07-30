import type {
  SpreadsheetPivotTableCommand,
  SpreadsheetPivotTableStyleReadModel,
} from "./spreadsheet-ui-session";
import { useUiStrings } from "./ui-i18n";

const PRESET_SWATCH_CLASSES = {
  none: {
    header: "bg-white",
    band: "bg-white",
    body: "bg-white",
  },
  lightGreen: {
    header: "bg-[#d9ead3]",
    band: "bg-[#edf6e9]",
    body: "bg-white",
  },
  mediumGreen: {
    header: "bg-[#548235]",
    band: "bg-[#e7f1e2]",
    body: "bg-white",
  },
} as const;

export function PivotTableStyleControl({
  style,
  onCommand,
}: {
  style: SpreadsheetPivotTableStyleReadModel;
  onCommand(command: SpreadsheetPivotTableCommand): void;
}) {
  const { t } = useUiStrings();
  return (
    <section
      data-testid="pivot-table-style"
      className="shrink-0 rounded-md border border-gray-200 bg-gray-50/70 px-2 py-2"
    >
      <div className="mb-1.5 text-[11px] font-semibold text-gray-600">
        {t("pivotTable.style")}
      </div>
      <div
        className="grid grid-cols-3 gap-1.5"
        role="radiogroup"
        aria-label={t("pivotTable.style")}
      >
        {style.presets.map((preset) => {
          const selected = preset.styleId === style.styleId;
          const swatch = PRESET_SWATCH_CLASSES[preset.styleId];
          return (
            <button
              key={preset.styleId}
              type="button"
              role="radio"
              aria-checked={selected}
              aria-label={t(`pivotTable.style.${preset.styleId}`)}
              data-testid={`pivot-style-preset-${preset.styleId}`}
              className={`rounded border p-1 text-left outline-none transition-colors focus:ring-1 focus:ring-green-600 ${
                selected
                  ? "border-green-700 bg-green-50 ring-1 ring-green-700"
                  : "border-gray-200 bg-white hover:border-gray-400"
              }`}
              onClick={() => onCommand(preset.command)}
            >
              <span className="grid h-8 grid-cols-3 grid-rows-3 overflow-hidden rounded-sm border border-gray-200">
                <span className={`col-span-3 ${swatch.header}`} />
                <span className={`col-span-3 ${swatch.band}`} />
                <span className={`col-span-3 ${swatch.body}`} />
              </span>
              <span className="mt-1 block truncate text-center text-[10px] text-gray-600">
                {t(`pivotTable.style.${preset.styleId}`)}
              </span>
            </button>
          );
        })}
      </div>
      <div className="mt-2 grid grid-cols-2 gap-x-2 gap-y-1">
        {style.options.map((option) => (
          <label
            key={option.id}
            className={`flex min-w-0 items-center gap-1.5 text-[10px] ${
              style.styleId === "none" ? "text-gray-400" : "text-gray-600"
            }`}
          >
            <input
              type="checkbox"
              data-testid={`pivot-style-option-${option.id}`}
              checked={option.checked}
              disabled={style.styleId === "none"}
              className="h-3.5 w-3.5 accent-green-700"
              onChange={() => onCommand(option.command)}
            />
            <span className="truncate">
              {t(`pivotTable.style.${option.id}`)}
            </span>
          </label>
        ))}
      </div>
    </section>
  );
}
