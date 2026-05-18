import { getResolvedCurrencySymbol } from "./spreadsheet-ui-session";
import { DisplayFormatControls } from "./toolbar-display-format-controls";
import { FontFamilyPicker } from "./toolbar-font-family-picker";
import { FontSizeControls } from "./toolbar-font-size-controls";
import { Separator } from "./toolbar-primitives";
import type {
  ToolbarFormattingStoreBridge,
} from "./use-toolbar-formatting-store-bridge";

interface ToolbarNumberFontSectionProps {
  formatting: ToolbarFormattingStoreBridge;
}

export function ToolbarNumberFontSection({
  formatting,
}: ToolbarNumberFontSectionProps) {
  const formattingModel = {
    ...formatting.viewModel.formatting,
    ...formatting.actions.formatting,
  };
  const effectiveCurrencySymbol = getResolvedCurrencySymbol(
    formattingModel.locale,
    formattingModel.currencySymbol,
  );

  return (
    <>
      <DisplayFormatControls
        currencySymbol={effectiveCurrencySymbol}
        locale={formattingModel.locale}
        functionLanguage={formattingModel.functionLanguage}
        dateOrderPreference={formattingModel.dateOrderPreference}
        decimalSeparator={formattingModel.decimalSeparator}
        thousandsSeparator={formattingModel.thousandsSeparator}
        previewCell={formattingModel.activeCellData}
        previewCellLabel={formattingModel.activeCellLabel}
        value={formattingModel.currentDisplayFormat}
        onChange={(displayFormat) => formattingModel.formatSelectedCells({ displayFormat })}
      />
      <FontFamilyPicker
        value={formattingModel.currentFontFamily}
        onChange={(fontFamily) => formattingModel.formatSelectedCells({ fontFamily })}
      />
      <FontSizeControls
        value={formattingModel.currentFontSize}
        onChange={(fontSize) => formattingModel.formatSelectedCells({ fontSize })}
      />
      <Separator />
    </>
  );
}
