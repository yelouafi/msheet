import { useEffect, useRef, useState } from "react";
import {
  getGridCellEditorVerticalInsets,
  type GridCellEditorOverlayViewModel,
  type GridCellEditorTextStyle,
} from "./spreadsheet-ui-renderer";
import {
  CELL_EDITOR_BORDER_WIDTH,
  CELL_LINE_HEIGHT,
} from "./cell-text-layout";
import {
  FormulaAutocompleteMenu,
  type FormulaAutocompleteMenuPlacement,
} from "./FormulaAutocompleteMenu";
import { FormulaSignatureHelp } from "./FormulaSignatureHelp";
import { useCellEditorEventHandlers } from "./use-cell-editor-event-handlers";
import { useCellEditorModel } from "./use-cell-editor-model";
import { useCellEditorSelectionSync } from "./use-cell-editor-selection-sync";
import {
  getCellEditorMenuVisibility,
  getCellEditorPreferredSignaturePlacement,
  isFormulaBarActiveElement,
} from "./cell-editor-model";
import { CellEditorSurface } from "./cell-editor-surface";
import { useGridFocusReturn } from "./use-grid-focus-return";
import {
  getDataValidationMessage,
  getDataValidationSourceErrorMessage,
} from "./data-validation-source-error";
import { useUiStrings } from "./ui-i18n";

interface CellEditorProps {
  model: GridCellEditorOverlayViewModel | null;
}

export function CellEditor({ model }: CellEditorProps) {
  const {
    actions,
    viewModel,
  } = useCellEditorModel();
  const { t } = useUiStrings();
  const {
    displayLanguage,
    editValidationError,
    editValidationMessageCode,
    editValidationSourceError,
    editorSelectionEnd,
    editorSelectionStart,
    editValue,
    keyboardTarget,
  } = viewModel;
  const inputRef = useRef<HTMLTextAreaElement>(null);
  const returnFocusToGrid = useGridFocusReturn();
  const [measuredHeight, setMeasuredHeight] = useState<number | null>(null);
  const [measuredWidth, setMeasuredWidth] = useState<number | null>(null);
  const [isEditorFocused, setIsEditorFocused] = useState(false);
  const [autocompletePlacement, setAutocompletePlacement] = useState<FormulaAutocompleteMenuPlacement | null>(null);
  const lineHeight = model?.lineHeight ?? CELL_LINE_HEIGHT;
  const formulaAssist = model?.formulaAssist ?? null;
  const [measuredContentHeight, setMeasuredContentHeight] = useState(lineHeight);
  const {
    cellHeight,
    cellWidth,
    editorContainerStyle,
    editorHeight,
    editorTextStyle,
    editorWidth,
    rect,
    textColor,
    verticalAlign,
  } = getMeasuredCellEditorModel(model, {
    measuredContentHeight,
    measuredHeight,
    measuredWidth,
  });
  const verticalInsets = getGridCellEditorVerticalInsets(
    cellHeight,
    measuredContentHeight,
    verticalAlign,
  );
  const {
    applySelectionFromStore,
    markHandledEditorKey,
    markUnhandledEditorKey,
    syncSelectionToStore,
  } = useCellEditorSelectionSync({
    activeSheetId: model?.sheetId ?? "",
    editingCell: model?.editingCell ?? null,
    editingSheetId: model?.sheetId ?? null,
    editorSelectionEnd,
    editorSelectionStart,
    editValue,
    inputRef,
    setEditorSelection: actions.setEditorSelection,
  });
  const cellEditorEvents = useCellEditorEventHandlers({
    commitEdit: actions.commitEdit,
    keyboardActions: actions.keyboard,
    onEditorBlur: () => {
      setIsEditorFocused(false);
    },
    onHandledEditorKey: markHandledEditorKey,
    onReturnFocusToGrid: returnFocusToGrid,
    onUnhandledEditorKey: markUnhandledEditorKey,
  });

  const resizeEditorToFitContent = () => {
    const input = inputRef.current;
    if (!input || !model) return;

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
    const nextVerticalInsets = getGridCellEditorVerticalInsets(
      cellHeight,
      contentHeight,
      verticalAlign,
    );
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
    if (model && inputRef.current) {
      // Don't steal focus from formula bar or other inputs
      const active = document.activeElement;
      if (!(active instanceof HTMLInputElement || active instanceof HTMLTextAreaElement)) {
        inputRef.current.focus();
      }
    }
  }, [model?.id]);

  useEffect(() => {
    setMeasuredHeight(null);
    setMeasuredWidth(null);
    setMeasuredContentHeight(lineHeight);
  }, [lineHeight, model?.id]);

  useEffect(() => {
    if (!model) {
      setMeasuredHeight(null);
      setMeasuredWidth(null);
      setMeasuredContentHeight(lineHeight);
      return;
    }

    resizeEditorToFitContent();
  }, [cellHeight, cellWidth, editValue, lineHeight, model?.id, verticalAlign]);

  // Hide in-cell editor when viewing a different sheet during cross-sheet formula editing
  if (!model || !rect) return null;

  const isFormulaBarActive = isFormulaBarActiveElement(
    typeof document === "undefined" ? null : document.activeElement,
  );
  const { showAutocompleteMenu, showSignatureHelp } = getCellEditorMenuVisibility({
    formulaAutocompleteAvailable: Boolean(formulaAssist?.autocomplete.result),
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
        formulaRefTextSegments={formulaAssist?.refTextSegments ?? []}
        inputRef={inputRef}
        textColor={textColor}
        onBlur={cellEditorEvents.onBlur}
        onChange={(e) => {
          const nextValue = e.target.value;
          const nextStart = e.target.selectionStart ?? nextValue.length;
          const nextEnd = e.target.selectionEnd ?? nextStart;

          actions.updateEditValue(nextValue, nextStart, nextEnd);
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
      {editValidationError ? (
        <div
          className="pointer-events-none absolute z-20 max-w-[280px] rounded border border-red-200 bg-red-50 px-2 py-1 text-[11px] leading-4 text-red-800 shadow-sm"
          data-testid="cell-editor-validation-error"
          role="alert"
          style={{
            left: `${rect.left}px`,
            position: "absolute",
            top: `${rect.top + editorHeight + 2}px`,
          }}
        >
          {editValidationSourceError
            ? getDataValidationSourceErrorMessage(editValidationSourceError, t)
            : getDataValidationMessage(editValidationError, t, editValidationMessageCode)}
        </div>
      ) : null}
      <FormulaAutocompleteMenu
        anchorRef={inputRef}
        result={formulaAssist?.autocomplete.result ?? null}
        activeIndex={formulaAssist?.autocomplete.activeIndex ?? 0}
        visible={showAutocompleteMenu}
        displayLanguage={displayLanguage}
        onHover={actions.setFormulaAutocompleteIndex}
        onSelect={actions.applyFormulaAutocomplete}
        onPlacementChange={setAutocompletePlacement}
      />
      <FormulaSignatureHelp
        anchorRef={inputRef}
        help={formulaAssist?.signatureHelp.result ?? null}
        visible={showSignatureHelp}
        displayLanguage={displayLanguage}
        argumentSeparator={formulaAssist?.argumentSeparator ?? ","}
        activeOptionIndex={formulaAssist?.signatureHelp.activeOptionIndex ?? -1}
        onHoverOption={actions.setFormulaSignatureOptionIndex}
        onSelectOption={actions.applyFormulaSignatureOption}
        preferredPlacement={getCellEditorPreferredSignaturePlacement(autocompletePlacement)}
      />
    </>
  );
}

function getMeasuredCellEditorModel(
  model: GridCellEditorOverlayViewModel | null,
  {
    measuredContentHeight,
    measuredHeight,
    measuredWidth,
  }: {
    measuredContentHeight: number;
    measuredHeight: number | null;
    measuredWidth: number | null;
  },
) {
  const cellWidth = model?.cellWidth ?? 0;
  const cellHeight = model?.cellHeight ?? 0;
  const editorWidth = Math.max(cellWidth, measuredWidth ?? cellWidth);
  const editorHeight = Math.max(cellHeight, measuredHeight ?? cellHeight);
  const rect = model
    ? {
        ...model.rect,
        width: editorWidth,
        height: editorHeight,
      }
    : null;
  const verticalAlign = model?.verticalAlign ?? "middle";
  const verticalInsets = getGridCellEditorVerticalInsets(
    cellHeight,
    measuredContentHeight,
    verticalAlign,
  );

  return {
    cellHeight,
    cellWidth,
    editorContainerStyle: rect
      ? {
          left: `${rect.left}px`,
          top: `${rect.top}px`,
          width: `${rect.width}px`,
          height: `${rect.height}px`,
        }
      : {},
    editorHeight,
    editorTextStyle: model
      ? ({
          ...model.editorTextStyle,
          paddingBottom: `${verticalInsets.bottom}px`,
          paddingTop: `${verticalInsets.top}px`,
        } satisfies GridCellEditorTextStyle)
      : {},
    editorWidth,
    lineHeight: model?.lineHeight ?? CELL_LINE_HEIGHT,
    rect,
    textColor: model?.textColor ?? "#000",
    verticalAlign,
  };
}
