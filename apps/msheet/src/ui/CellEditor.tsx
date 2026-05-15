import { useEffect, useRef, useState } from "react";
import {
  type GridLayoutMetrics,
  type LayoutRect,
} from "./spreadsheet-ui-layout";
import { gridRenderController } from "./grid-render-controller";
import {
  type GridRenderTransaction,
  type GridRendererRuntimeWindowModel,
} from "./spreadsheet-ui-renderer";
import {
  CELL_EDITOR_BORDER_WIDTH,
  getCellLineHeight,
  getEditorVerticalInsets,
} from "./cell-text-layout";
import {
  FormulaAutocompleteMenu,
  type FormulaAutocompleteMenuPlacement,
} from "./FormulaAutocompleteMenu";
import { FormulaSignatureHelp } from "./FormulaSignatureHelp";
import { useCellEditorEventHandlers } from "./use-cell-editor-event-handlers";
import { useCellEditorStoreBridge } from "./use-cell-editor-store-bridge";
import { useCellEditorSelectionSync } from "./use-cell-editor-selection-sync";
import {
  getCellEditorLayoutModel,
  getCellEditorMenuVisibility,
  getCellEditorPreferredSignaturePlacement,
  isFormulaBarActiveElement,
} from "./cell-editor-model";
import { CellEditorSurface } from "./cell-editor-surface";

interface CellEditorProps {
  gridWindow: GridRendererRuntimeWindowModel;
  layout: GridLayoutMetrics;
}

export function CellEditor({ gridWindow, layout }: CellEditorProps) {
  const { renderTransaction } = gridWindow;
  const {
    activeFormulaAutocompleteIndex,
    activeFormulaSignatureOptionIndex,
    activeSheetId,
    applyFormulaAutocomplete,
    applyFormulaSignatureOption,
    argumentSeparator,
    bounds,
    cell,
    commitEdit,
    displayLanguage,
    editingCell,
    editingSheetId,
    editorSelectionEnd,
    editorSelectionStart,
    editValue,
    formulaAutocomplete,
    formulaRefTextSegments,
    formulaSignatureHelp,
    keyboardTarget,
    setEditorSelection,
    setEditValue,
    setFormulaAutocompleteIndex,
    setFormulaSignatureOptionIndex,
  } = useCellEditorStoreBridge();
  const inputRef = useRef<HTMLTextAreaElement>(null);
  const [measuredHeight, setMeasuredHeight] = useState<number | null>(null);
  const [measuredWidth, setMeasuredWidth] = useState<number | null>(null);
  const [isEditorFocused, setIsEditorFocused] = useState(false);
  const [autocompletePlacement, setAutocompletePlacement] = useState<FormulaAutocompleteMenuPlacement | null>(null);
  const initialLineHeight = getCellLineHeight(cell);
  const [measuredContentHeight, setMeasuredContentHeight] = useState(initialLineHeight);
  const isVisible = editingCell !== null && activeSheetId === editingSheetId;
  const layoutModel = getCellEditorLayoutModel({
    bounds,
    cell,
    layout,
    measuredContentHeight,
    measuredHeight,
    measuredWidth,
  });
  const {
    cellHeight,
    cellWidth,
    editorHeight,
    editorTextStyle,
    editorWidth,
    lineHeight,
    rect,
    textColor,
    verticalAlign,
  } = layoutModel;
  const editorContainerStyle = rect
    ? {
        ...layoutModel.editorContainerStyle,
        ...getEditorRenderRect(renderTransaction, rect, editorWidth, editorHeight),
      }
    : layoutModel.editorContainerStyle;
  const verticalInsets = getEditorVerticalInsets(cellHeight, measuredContentHeight, verticalAlign);
  const {
    applySelectionFromStore,
    markHandledEditorKey,
    markUnhandledEditorKey,
    syncSelectionToStore,
  } = useCellEditorSelectionSync({
    activeSheetId,
    editingCell,
    editingSheetId,
    editorSelectionEnd,
    editorSelectionStart,
    editValue,
    inputRef,
    setEditorSelection,
  });
  const cellEditorEvents = useCellEditorEventHandlers({
    commitEdit,
    onEditorBlur: () => {
      setIsEditorFocused(false);
    },
    onHandledEditorKey: markHandledEditorKey,
    onUnhandledEditorKey: markUnhandledEditorKey,
  });

  const resizeEditorToFitContent = () => {
    const input = inputRef.current;
    if (!input || !isVisible) return;

    input.style.width = `${cellWidth}px`;
    input.style.height = "0px";
    const contentWidth = Math.max(
      cellWidth,
      input.scrollWidth + (CELL_EDITOR_BORDER_WIDTH * 2),
    );
    const contentHeight = Math.max(
      lineHeight,
      input.scrollHeight - verticalInsets.top - verticalInsets.bottom,
    );
    const nextVerticalInsets = getEditorVerticalInsets(cellHeight, contentHeight, verticalAlign);
    const nextHeight = Math.max(
      cellHeight,
      contentHeight + nextVerticalInsets.top + nextVerticalInsets.bottom + (CELL_EDITOR_BORDER_WIDTH * 2),
    );
    input.style.width = `${contentWidth}px`;
    input.style.height = `${nextHeight}px`;
    setMeasuredWidth((current) => (current === contentWidth ? current : contentWidth));
    setMeasuredContentHeight((current) => (current === contentHeight ? current : contentHeight));
    setMeasuredHeight((current) => (current === nextHeight ? current : nextHeight));
  };

  useEffect(() => {
    if (editingCell && inputRef.current && activeSheetId === editingSheetId) {
      // Don't steal focus from formula bar or other inputs
      const active = document.activeElement;
      if (!(active instanceof HTMLInputElement || active instanceof HTMLTextAreaElement)) {
        inputRef.current.focus();
      }
    }
  }, [editingCell, activeSheetId, editingSheetId]);

  useEffect(() => {
    if (!isVisible) {
      setMeasuredHeight(null);
      setMeasuredWidth(null);
      setMeasuredContentHeight(lineHeight);
      return;
    }

    resizeEditorToFitContent();
  }, [cellHeight, cellWidth, editValue, isVisible, lineHeight, verticalAlign]);

  // Hide in-cell editor when viewing a different sheet during cross-sheet formula editing
  if (!editingCell || activeSheetId !== editingSheetId || !bounds || !rect) return null;

  const isFormulaBarActive = isFormulaBarActiveElement(
    typeof document === "undefined" ? null : document.activeElement,
  );
  const { showAutocompleteMenu, showSignatureHelp } = getCellEditorMenuVisibility({
    formulaAutocompleteAvailable: Boolean(formulaAutocomplete),
    isEditorFocused,
    isFormulaBarActive,
    keyboardTarget,
  });

  return (
    <>
      <CellEditorSurface
        cellHeight={cellHeight}
        cellWidth={cellWidth}
        editValue={editValue}
        editorContainerStyle={editorContainerStyle}
        editorHeight={editorHeight}
        editorTextStyle={editorTextStyle}
        editorWidth={editorWidth}
        formulaRefTextSegments={formulaRefTextSegments}
        inputRef={inputRef}
        textColor={textColor}
        onBlur={cellEditorEvents.onBlur}
        onChange={(e) => {
          const nextValue = e.target.value;
          const nextStart = e.target.selectionStart ?? nextValue.length;
          const nextEnd = e.target.selectionEnd ?? nextStart;

          setEditValue(nextValue);
          setEditorSelection(nextStart, nextEnd, true);
          setFormulaAutocompleteIndex(0);
          markHandledEditorKey();
          requestAnimationFrame(() => {
            resizeEditorToFitContent();
          });
        }}
        onPointerDown={(e) => e.stopPropagation()}
        onKeyUp={() => {
          syncSelectionToStore();
        }}
        onClick={() => {
          syncSelectionToStore();
        }}
        onFocus={() => {
          setIsEditorFocused(true);
          applySelectionFromStore();
        }}
        onKeyDown={cellEditorEvents.onKeyDown}
      />
      <FormulaAutocompleteMenu
        anchorRef={inputRef}
        result={formulaAutocomplete}
        activeIndex={activeFormulaAutocompleteIndex}
        visible={showAutocompleteMenu}
        displayLanguage={displayLanguage}
        onHover={setFormulaAutocompleteIndex}
        onSelect={applyFormulaAutocomplete}
        onPlacementChange={setAutocompletePlacement}
      />
      <FormulaSignatureHelp
        anchorRef={inputRef}
        help={formulaSignatureHelp}
        visible={showSignatureHelp}
        displayLanguage={displayLanguage}
        argumentSeparator={argumentSeparator}
        activeOptionIndex={activeFormulaSignatureOptionIndex}
        onHoverOption={setFormulaSignatureOptionIndex}
        onSelectOption={applyFormulaSignatureOption}
        preferredPlacement={getCellEditorPreferredSignaturePlacement(autocompletePlacement)}
      />
    </>
  );
}

function getEditorRenderRect(
  renderTransaction: GridRenderTransaction,
  anchorRect: LayoutRect,
  editorWidth: number,
  editorHeight: number,
): LayoutRect {
  return gridRenderController.getSheetOverlayRenderGeometry(
    renderTransaction,
    {
      ...anchorRect,
      width: editorWidth,
      height: editorHeight,
    },
    { anchorRect },
  )?.rect ?? {
    ...anchorRect,
    width: editorWidth,
    height: editorHeight,
  };
}
