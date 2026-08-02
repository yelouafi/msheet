import { useRef, useState } from "react";
import { FormulaAutocompleteMenu } from "./FormulaAutocompleteMenu";
import { FormulaSignatureHelp } from "./FormulaSignatureHelp";
import type { FormulaAutocompleteMenuPlacement } from "./FormulaAutocompleteMenu";
import {
  getFormulaBarPreferredSignaturePlacement,
  getFormulaBarSignatureHelpVisibility,
} from "./formula-bar-model";
import { FormulaBarNameBox } from "./formula-bar-name-box";
import { useFormulaBarKeyboardHandlers } from "./use-formula-bar-keyboard-handlers";
import { useFormulaBarModel } from "./use-formula-bar-model";
import { useFormulaBarSelectionSync } from "./use-formula-bar-selection-sync";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { useUiStrings } from "./ui-i18n";

const COLLAPSED_FORMULA_BAR_HEIGHT = 28;
const EXPANDED_FORMULA_BAR_HEIGHT = 96;

export function FormulaBar() {
  const { t } = useUiStrings();
  const {
    actions,
    viewModel,
  } = useFormulaBarModel();
  const {
    activeFormulaAutocompleteIndex,
    activeFormulaSignatureOptionIndex,
    activeSheetId,
    argumentSeparator,
    displayLanguage,
    displayValue,
    editingCell,
    editingSheetId,
    editorSelectionEnd,
    editorSelectionStart,
    editValue,
    formulaAutocomplete,
    formulaSignatureHelp,
    keyboardTarget,
    nameBoxDisplay,
  } = viewModel;

  const inputRef = useRef<HTMLTextAreaElement>(null);
  const [isFormulaBarFocused, setIsFormulaBarFocused] = useState(false);
  const [expanded, setExpanded] = useState(false);
  const [autocompletePlacement, setAutocompletePlacement] = useState<FormulaAutocompleteMenuPlacement | null>(null);
  const returnFocusToGrid = useGridFocusReturn();
  const isCrossSheet = Boolean(editingCell && editingSheetId && activeSheetId !== editingSheetId);
  const {
    applySelectionFromStore,
    markHandledEditorKey,
    markUnhandledEditorKey,
    syncSelectionToStore,
  } = useFormulaBarSelectionSync({
    editingCell,
    editorSelectionEnd,
    editorSelectionStart,
    editValue,
    inputRef,
    isCrossSheet,
    setEditorSelection: actions.setEditorSelection,
  });
  const formulaBarKeyboardHandlers = useFormulaBarKeyboardHandlers({
    keyboardActions: actions.keyboard,
    onHandledEditorKey: markHandledEditorKey,
    onReturnFocusToGrid: returnFocusToGrid,
    onUnhandledEditorKey: markUnhandledEditorKey,
  });

  const isFormulaBarActive = typeof document !== "undefined" && document.activeElement === inputRef.current;
  const showSignatureHelp = getFormulaBarSignatureHelpVisibility({
    isCrossSheet,
    isFormulaBarActive,
    isFormulaBarFocused,
    keyboardTarget,
  });
  const formulaBarHeight = expanded
    ? EXPANDED_FORMULA_BAR_HEIGHT
    : COLLAPSED_FORMULA_BAR_HEIGHT;

  return (
    <div
      data-testid="formula-bar"
      className="flex items-stretch border-b border-gray-300 bg-white"
      style={{ height: `${formulaBarHeight}px` }}
    >
      <FormulaBarNameBox
        commitNameBoxValue={actions.commitNameBoxValue}
        isEditing={Boolean(editingCell)}
        nameBoxDisplay={nameBoxDisplay}
      />
      <div className="flex min-w-0 flex-1 items-start px-1">
        <span className="mr-1 select-none pt-1 text-[13px] italic text-gray-400">fx</span>
        <textarea
          ref={inputRef}
          aria-label="Formula bar"
          className="h-full min-w-0 flex-1 resize-none overflow-y-auto bg-transparent py-1 text-[13px] leading-5 outline-none whitespace-pre-wrap break-words"
          rows={1}
          spellCheck={false}
          style={{ height: `${formulaBarHeight}px` }}
          value={displayValue}
          onChange={(e) => {
            const nextValue = e.target.value;
            const nextStart = e.target.selectionStart ?? nextValue.length;
            const nextEnd = e.target.selectionEnd ?? nextStart;

            actions.updateEditValue(nextValue, nextStart, nextEnd);
            markHandledEditorKey();
          }}
          onKeyUp={() => {
            syncSelectionToStore();
          }}
          onClick={(event) => {
            if (!editingCell) {
              const start = event.currentTarget.selectionStart ?? displayValue.length;
              const end = event.currentTarget.selectionEnd ?? start;
              actions.startEditingAtSelection(start, end);
              return;
            }

            syncSelectionToStore();
          }}
          onFocus={(event) => {
            setIsFormulaBarFocused(true);
            if (!editingCell) {
              const start = event.currentTarget.selectionStart ?? displayValue.length;
              const end = event.currentTarget.selectionEnd ?? start;
              actions.startEditingAtSelection(start, end);
            } else {
              applySelectionFromStore();
            }
          }}
          onBlur={() => {
            setIsFormulaBarFocused(false);
          }}
          onKeyDown={formulaBarKeyboardHandlers.onKeyDown}
        />
      </div>
      {editingCell ? (
        <div className="flex shrink-0 items-start gap-0.5 border-l border-gray-200 px-1 pt-0.5">
          <button
            type="button"
            className="flex h-6 w-6 items-center justify-center rounded text-[15px] text-gray-500 hover:bg-gray-100 hover:text-gray-800"
            aria-label={t("formulaBar.cancel")}
            title={t("formulaBar.cancel")}
            onMouseDown={(event) => event.preventDefault()}
            onClick={() => {
              actions.cancelEdit();
              returnFocusToGrid();
            }}
          >
            ×
          </button>
          <button
            type="button"
            className="flex h-6 w-6 items-center justify-center rounded text-[14px] text-green-700 hover:bg-green-50"
            aria-label={t("formulaBar.accept")}
            title={t("formulaBar.accept")}
            onMouseDown={(event) => event.preventDefault()}
            onClick={() => {
              actions.commitEdit();
              returnFocusToGrid();
            }}
          >
            ✓
          </button>
        </div>
      ) : null}
      <button
        type="button"
        data-testid="formula-bar-expand-button"
        className="flex w-7 shrink-0 items-start justify-center border-l border-gray-200 pt-1 text-[13px] text-gray-500 hover:bg-gray-50 hover:text-gray-800"
        aria-label={expanded ? t("formulaBar.collapse") : t("formulaBar.expand")}
        aria-pressed={expanded}
        title={expanded ? t("formulaBar.collapse") : t("formulaBar.expand")}
        onMouseDown={(event) => event.preventDefault()}
        onClick={() => setExpanded((value) => !value)}
      >
        {expanded ? "⌃" : "⌄"}
      </button>
      <FormulaAutocompleteMenu
        anchorRef={inputRef}
        result={formulaAutocomplete}
        activeIndex={activeFormulaAutocompleteIndex}
        visible={isFormulaBarFocused}
        displayLanguage={displayLanguage}
        onHover={actions.setFormulaAutocompleteIndex}
        onSelect={actions.applyFormulaAutocomplete}
        onPlacementChange={setAutocompletePlacement}
      />
      <FormulaSignatureHelp
        anchorRef={inputRef}
        help={formulaSignatureHelp}
        visible={showSignatureHelp}
        displayLanguage={displayLanguage}
        argumentSeparator={argumentSeparator}
        activeOptionIndex={activeFormulaSignatureOptionIndex}
        onHoverOption={actions.setFormulaSignatureOptionIndex}
        onSelectOption={actions.applyFormulaSignatureOption}
        preferredPlacement={getFormulaBarPreferredSignaturePlacement(autocompletePlacement)}
      />
    </div>
  );
}
