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
  return (
    <>
      <DisplayFormatControls
        currencySymbol={formattingModel.resolvedCurrencySymbol}
        locale={formattingModel.locale}
        functionLanguage={formattingModel.functionLanguage}
        dateOrderPreference={formattingModel.dateOrderPreference}
        decimalSeparator={formattingModel.decimalSeparator}
        thousandsSeparator={formattingModel.thousandsSeparator}
        previewCell={formattingModel.activeCellData}
        previewCellLabel={formattingModel.activeCellLabel}
        value={formattingModel.currentDisplayFormat}
        shortcuts={formattingModel.displayFormatShortcuts}
        onDispatchCommand={formattingModel.dispatchCommand}
      />
      <FontFamilyPicker
        value={formattingModel.currentFontFamily}
        onChange={(fontFamily) => formattingModel.dispatchCommand({ kind: "setFontFamily", fontFamily })}
      />
      <FontSizeControls
        value={formattingModel.currentFontSize}
        onChange={(fontSize) => formattingModel.dispatchCommand({ kind: "setFontSize", fontSize })}
      />
      <Separator />
    </>
  );
}
