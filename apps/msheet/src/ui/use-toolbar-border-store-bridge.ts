import { useCallback } from "react";
import { useHasBorderInSelection } from "../store/toolbar-selectors";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { BorderLineStyle, BorderPreset } from "./spreadsheet-ui-session";
import { useGridFocusReturn } from "./use-grid-focus-return";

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
  const rawApplyBorderPreset = useSpreadsheetStore((state) => state.applyBorderPreset);
  const hasSelectionBorders = useHasBorderInSelection();
  const returnFocusToGrid = useGridFocusReturn();
  const applyBorderPreset = useCallback<ToolbarBorderStoreBridge["applyBorderPreset"]>(
    (preset) => {
      rawApplyBorderPreset(preset);
      returnFocusToGrid();
    },
    [rawApplyBorderPreset, returnFocusToGrid],
  );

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
