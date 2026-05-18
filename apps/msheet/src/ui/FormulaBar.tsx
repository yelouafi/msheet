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
import { useFormulaBarSelectionSync } from "./use-formula-bar-selection-sync";
import { useFormulaBarStoreBridge } from "./use-formula-bar-store-bridge";
import { useGridFocusReturn } from "./use-grid-focus-return";

const FORMULA_BAR_HEIGHT = 28;

export function FormulaBar() {
  const {
    activeFormulaAutocompleteIndex,
    activeFormulaSignatureOptionIndex,
    activeSheetId,
    applyFormulaAutocomplete,
    applyFormulaSignatureOption,
    argumentSeparator,
    defineNamedRange,
    displayLanguage,
    displayValue,
    editingCell,
    editingSheetId,
    editorSelectionEnd,
    editorSelectionStart,
    editValue,
    formulaAutocomplete,
    formulaSignatureHelp,
    goTo,
    keyboardTarget,
    nameBoxDisplay,
    setEditorSelection,
    setEditValue,
    setFormulaAutocompleteIndex,
    setFormulaSignatureOptionIndex,
    startEditing,
  } = useFormulaBarStoreBridge();

  const inputRef = useRef<HTMLTextAreaElement>(null);
  const [isFormulaBarFocused, setIsFormulaBarFocused] = useState(false);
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
    setEditorSelection,
  });
  const formulaBarKeyboardHandlers = useFormulaBarKeyboardHandlers({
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

  return (
    <div
      data-testid="formula-bar"
      className="flex items-stretch border-b border-gray-300 bg-white"
      style={{ height: `${FORMULA_BAR_HEIGHT}px` }}
    >
      <FormulaBarNameBox
        defineNamedRange={defineNamedRange}
        goTo={goTo}
        isEditing={Boolean(editingCell)}
        nameBoxDisplay={nameBoxDisplay}
      />
      <div className="flex flex-1 items-start px-1">
        <span className="mr-1 select-none pt-1 text-[13px] italic text-gray-400">fx</span>
        <textarea
          ref={inputRef}
          aria-label="Formula bar"
          className="h-full flex-1 resize-none overflow-y-auto bg-transparent py-1 text-[13px] leading-5 outline-none whitespace-pre-wrap break-words"
          rows={1}
          spellCheck={false}
          style={{ height: `${FORMULA_BAR_HEIGHT}px` }}
          value={displayValue}
          onChange={(e) => {
            const nextValue = e.target.value;
            const nextStart = e.target.selectionStart ?? nextValue.length;
            const nextEnd = e.target.selectionEnd ?? nextStart;

            if (!editingCell) {
              startEditing(nextValue);
            } else {
              setEditValue(nextValue);
            }
            setEditorSelection(nextStart, nextEnd, true);
            setFormulaAutocompleteIndex(0);
            markHandledEditorKey();
          }}
          onKeyUp={() => {
            syncSelectionToStore();
          }}
          onClick={(event) => {
            if (!editingCell) {
              const start = event.currentTarget.selectionStart ?? displayValue.length;
              const end = event.currentTarget.selectionEnd ?? start;
              startEditing();
              setEditorSelection(start, end);
              return;
            }

            syncSelectionToStore();
          }}
          onFocus={() => {
            setIsFormulaBarFocused(true);
            if (!editingCell) {
              startEditing();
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
      <FormulaAutocompleteMenu
        anchorRef={inputRef}
        result={formulaAutocomplete}
        activeIndex={activeFormulaAutocompleteIndex}
        visible={isFormulaBarFocused}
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
        preferredPlacement={getFormulaBarPreferredSignaturePlacement(autocompletePlacement)}
      />
    </div>
  );
}
