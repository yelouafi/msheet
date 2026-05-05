import { useHasBorderInSelection } from "../store/toolbar-selectors";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { BorderLineStyle, BorderPreset } from "./spreadsheet-ui-session";

export interface ToolbarBorderStoreBridge {
  applyBorderPreset: (preset: BorderPreset) => void;
  hasSelectionBorders: boolean;
  nextBorderColor: string;
  nextBorderLineStyle: BorderLineStyle;
  nextBorderWidth: number;
  setNextBorderColor: (color: string) => void;
  setNextBorderLineStyle: (lineStyle: BorderLineStyle) => void;
  setNextBorderWidth: (width: number) => void;
}

export function useToolbarBorderStoreBridge(): ToolbarBorderStoreBridge {
  const nextBorderColor = useSpreadsheetStore((state) => state.nextBorderColor);
  const nextBorderWidth = useSpreadsheetStore((state) => state.nextBorderWidth);
  const nextBorderLineStyle = useSpreadsheetStore((state) => state.nextBorderLineStyle);
  const setNextBorderColor = useSpreadsheetStore((state) => state.setNextBorderColor);
  const setNextBorderWidth = useSpreadsheetStore((state) => state.setNextBorderWidth);
  const setNextBorderLineStyle = useSpreadsheetStore((state) => state.setNextBorderLineStyle);
  const applyBorderPreset = useSpreadsheetStore((state) => state.applyBorderPreset);
  const hasSelectionBorders = useHasBorderInSelection();

  return {
    applyBorderPreset,
    hasSelectionBorders,
    nextBorderColor,
    nextBorderLineStyle,
    nextBorderWidth,
    setNextBorderColor,
    setNextBorderLineStyle,
    setNextBorderWidth,
  };
}
