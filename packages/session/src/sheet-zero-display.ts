import type {CellData} from "@msheet/core/types";
import type {DeepReadonly} from "@msheet/core/readonly";
import {isNumericValue} from "@msheet/core/numeric";
import {getCompiledDisplayFormat} from "@msheet/formula/display-format";
import {selectDisplayFormatSection} from "@msheet/formula/display-format-compiler";
import type {FormattedCellDisplay} from "./cell-display";

/** Apply sheet presentation after formatting: the display cache is sheet-independent. */
export function applySheetZeroDisplay(display: FormattedCellDisplay, cell: DeepReadonly<CellData> | undefined,
  showZeros: boolean): FormattedCellDisplay {
  if (showZeros || !isNumericValue(cell?.value) || cell.value.value !== 0) return display;
  const compiled = getCompiledDisplayFormat(cell.format?.displayFormat);
  if (compiled?.sections[2] && selectDisplayFormatSection(compiled, 0)?.section === compiled.sections[2]) return display;
  const {fill: _fill, ...plain} = display;
  return {...plain, text: ""};
}
