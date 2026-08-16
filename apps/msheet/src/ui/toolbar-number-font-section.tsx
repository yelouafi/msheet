import { DisplayFormatControls } from "./toolbar-display-format-controls";
import { FontFamilyPicker } from "./toolbar-font-family-picker";
import { FontSizeControls } from "./toolbar-font-size-controls";
import { Separator } from "./toolbar-primitives";
import type {
  ToolbarFormattingModel,
} from "./use-toolbar-formatting-model";

interface ToolbarNumberFontSectionProps {
  compact?: boolean;
  condensed?: boolean;
  formatting: ToolbarFormattingModel;
}

export function ToolbarNumberFontSection({
  compact = false,
  condensed = false,
  formatting,
}: ToolbarNumberFontSectionProps) {
  const formattingModel = {
    ...formatting.viewModel.formatting,
    ...formatting.actions.formatting,
  };
  return (
    <>
      <DisplayFormatControls
        compact={compact}
        condensed={condensed}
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
      {!condensed ? (
        <FontFamilyPicker
          value={formattingModel.currentFontFamily}
          onChange={(fontFamily) => formattingModel.dispatchCommand({ kind: "setFontFamily", fontFamily })}
        />
      ) : null}
      <FontSizeControls
        value={formattingModel.currentFontSize}
        onChange={(fontSize) => formattingModel.dispatchCommand({ kind: "setFontSize", fontSize })}
      />
      <Separator />
    </>
  );
}
