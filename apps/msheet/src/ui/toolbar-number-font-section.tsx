import { getResolvedCurrencySymbol } from "./spreadsheet-ui-session";
import { DisplayFormatControls } from "./toolbar-display-format-controls";
import { FontFamilyPicker } from "./toolbar-font-family-picker";
import { FontSizeControls } from "./toolbar-font-size-controls";
import { Separator } from "./toolbar-primitives";
import type { ToolbarFormattingStoreBridge } from "./use-toolbar-formatting-store-bridge";

interface ToolbarNumberFontSectionProps {
  formatting: ToolbarFormattingStoreBridge;
}

export function ToolbarNumberFontSection({
  formatting,
}: ToolbarNumberFontSectionProps) {
  const effectiveCurrencySymbol = getResolvedCurrencySymbol(
    formatting.locale,
    formatting.currencySymbol,
  );

  return (
    <>
      <DisplayFormatControls
        currencySymbol={effectiveCurrencySymbol}
        locale={formatting.locale}
        functionLanguage={formatting.functionLanguage}
        dateOrderPreference={formatting.dateOrderPreference}
        decimalSeparator={formatting.decimalSeparator}
        thousandsSeparator={formatting.thousandsSeparator}
        previewCell={formatting.activeCellData}
        previewCellLabel={formatting.activeCellLabel}
        value={formatting.currentDisplayFormat}
        onChange={(displayFormat) => formatting.formatSelectedCells({ displayFormat })}
      />
      <FontFamilyPicker
        value={formatting.currentFontFamily}
        onChange={(fontFamily) => formatting.formatSelectedCells({ fontFamily })}
      />
      <FontSizeControls
        value={formatting.currentFontSize}
        onChange={(fontSize) => formatting.formatSelectedCells({ fontSize })}
      />
      <Separator />
    </>
  );
}
