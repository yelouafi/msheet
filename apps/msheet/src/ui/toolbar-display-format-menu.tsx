import {
  getDisplayFormatMenuSections,
  getDisplayFormatPreview,
  isCustomDisplayFormatValue,
  type SpreadsheetSettings,
} from "./spreadsheet-ui-session";
import { useUiStrings } from "./ui-i18n";

interface DisplayFormatMenuProps {
  id: string;
  currencySymbol: string;
  locale?: string;
  functionLanguage?: SpreadsheetSettings["functionLanguage"];
  dateOrderPreference: SpreadsheetSettings["dateOrderPreference"];
  decimalSeparator: string;
  thousandsSeparator: string;
  value: string | undefined;
  onCustomFormat: () => void;
  onSelectFormat: (value: string | undefined) => void;
}

export function DisplayFormatMenu({
  id,
  currencySymbol,
  locale,
  functionLanguage,
  dateOrderPreference,
  decimalSeparator,
  thousandsSeparator,
  value,
  onCustomFormat,
  onSelectFormat,
}: DisplayFormatMenuProps) {
  const { t } = useUiStrings();
  const customPreview = isCustomDisplayFormatValue(value, currencySymbol, locale, dateOrderPreference)
    ? value
    : t("toolbar.displayFormat.typePattern");
  const displayFormatMenuSections = getDisplayFormatMenuSections({
    currencySymbol,
    locale,
    dateOrderPreference,
  });

  return (
    <div
      id={id}
      role="menu"
      aria-label={t("toolbar.numberFormatOptions")}
      className="absolute left-0 top-full z-40 mt-1.5 w-[320px] rounded-xl border border-gray-200 bg-white p-1.5 shadow-[0_16px_40px_rgba(15,23,42,0.16)]"
    >
      {displayFormatMenuSections.map((section, sectionIndex) => (
        <div
          key={sectionIndex}
          className={`${sectionIndex > 0 ? "mt-1.5 border-t border-gray-200 pt-1.5" : ""}`}
        >
          {section.map((option) => {
            const selected = option.kind === "custom"
              ? isCustomDisplayFormatValue(value, currencySymbol, locale, dateOrderPreference)
              : option.displayFormat === value || (!option.displayFormat && !value);
            const preview = option.kind === "custom"
              ? customPreview
              : getDisplayFormatPreview(
                option,
                locale,
                dateOrderPreference,
                decimalSeparator,
                thousandsSeparator,
                functionLanguage,
              );
            const label = t(option.labelKey);
            return (
              <button
                key={`${option.id}-${option.displayFormat ?? "automatic"}`}
                type="button"
                role={option.kind === "custom" ? "menuitem" : "menuitemradio"}
                aria-checked={option.kind === "custom" ? undefined : selected}
                className="relative grid w-full grid-cols-[minmax(0,1fr)_auto] items-center gap-2.5 rounded-lg py-2 pl-5 pr-2.5 text-left hover:bg-gray-100"
                onClick={() => {
                  if (option.kind === "custom") {
                    onCustomFormat();
                    return;
                  }
                  onSelectFormat(option.displayFormat);
                }}
              >
                {selected ? (
                  <span className="absolute left-1.5 top-1/2 -translate-y-1/2 text-[14px] text-blue-600" aria-hidden="true">
                    {"\u2713"}
                  </span>
                ) : null}
                <span className="truncate text-[14px] text-gray-800">{label}</span>
                <span className="truncate text-[13px] text-gray-500">{preview}</span>
              </button>
            );
          })}
        </div>
      ))}
    </div>
  );
}
