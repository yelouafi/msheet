import type {
  SpreadsheetPivotTableDestinationSheetReadModel,
} from "./spreadsheet-ui-session";
import { useUiStrings } from "./ui-i18n";

export type PivotTableDestinationMode = "newSheet" | "existingSheet";

interface PivotTableDestinationFieldsProps {
  allowNewSheet: boolean;
  anchor: string;
  mode: PivotTableDestinationMode;
  onAnchorChange(anchor: string): void;
  onModeChange?(mode: PivotTableDestinationMode): void;
  onSheetIdChange(sheetId: string): void;
  sheetId: string;
  sheets: readonly SpreadsheetPivotTableDestinationSheetReadModel[];
}

export function PivotTableDestinationFields({
  allowNewSheet,
  anchor,
  mode,
  onAnchorChange,
  onModeChange,
  onSheetIdChange,
  sheetId,
  sheets,
}: PivotTableDestinationFieldsProps) {
  const { t } = useUiStrings();

  return (
    <fieldset>
      <legend className="text-[11px] font-semibold uppercase tracking-wide text-gray-500">
        {t("pivotTable.destination")}
      </legend>
      {allowNewSheet ? (
        <div className="mt-1.5 grid grid-cols-2 gap-2">
          <label
            className={`flex h-9 items-center gap-2 rounded-lg border px-2.5 text-[12px] text-gray-800 ${
              mode === "newSheet"
                ? "border-green-700/50 bg-green-50/50"
                : "border-gray-200 bg-white"
            }`}
          >
            <input
              type="radio"
              name="pivot-destination"
              checked={mode === "newSheet"}
              className="accent-green-700"
              onChange={() => onModeChange?.("newSheet")}
            />
            {t("pivotTable.newWorksheet")}
          </label>
          <label
            className={`flex h-9 items-center gap-2 rounded-lg border px-2.5 text-[12px] text-gray-800 ${
              mode === "existingSheet"
                ? "border-green-700/50 bg-green-50/50"
                : "border-gray-200 bg-white"
            }`}
          >
            <input
              type="radio"
              name="pivot-destination"
              checked={mode === "existingSheet"}
              className="accent-green-700"
              onChange={() => onModeChange?.("existingSheet")}
            />
            {t("pivotTable.existingWorksheet")}
          </label>
        </div>
      ) : null}

      {mode === "existingSheet" ? (
        <div className={`${allowNewSheet ? "mt-2" : "mt-1.5"} grid grid-cols-[minmax(0,1fr)_112px] gap-2`}>
          <label className="min-w-0">
            <span className="sr-only">{t("pivotTable.worksheet")}</span>
            <select
              aria-label={t("pivotTable.worksheet")}
              data-testid="pivot-table-destination-sheet"
              value={sheetId}
              className="h-9 w-full rounded-lg border border-gray-200 bg-white px-2.5 text-[12px] text-gray-800 outline-none focus:border-green-700"
              onChange={(event) => onSheetIdChange(event.currentTarget.value)}
            >
              {sheets.map((sheet) => (
                <option key={sheet.id} value={sheet.id}>
                  {sheet.name}
                </option>
              ))}
            </select>
          </label>
          <label>
            <span className="sr-only">{t("pivotTable.location")}</span>
            <input
              type="text"
              aria-label={t("pivotTable.location")}
              data-testid="pivot-table-destination-anchor"
              value={anchor}
              placeholder="A1"
              autoCapitalize="characters"
              spellCheck={false}
              className="h-9 w-full rounded-lg border border-gray-200 bg-white px-2.5 font-mono text-[12px] uppercase text-gray-800 outline-none placeholder:text-gray-400 focus:border-green-700"
              onChange={(event) => onAnchorChange(event.currentTarget.value)}
            />
          </label>
        </div>
      ) : null}
    </fieldset>
  );
}
