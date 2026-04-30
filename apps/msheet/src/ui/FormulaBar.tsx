import { useEffect, useMemo, useRef, useState } from "react";
import {
  useFormulaAutocomplete,
  useFormulaSignatureHelp,
  useFormulaSignatureOptionIndex,
} from "../store/selectors";
import { engine, useSpreadsheetStore } from "../store/spreadsheet-store";
import { cellValueToClipboardText } from "@msheet/workbook/clipboard";
import { getLocalizedCellEditorInput } from "@msheet/workbook/cell-source";
import { coordToLabel, cellKey } from "@msheet/core/cell-address";
import { resolveFormulaDialect } from "@msheet/workbook/formula/dialect";
import { findNamedRangeForBounds } from "@msheet/workbook/named-ranges";
import { getSelectionBounds } from "@msheet/workbook/selection/selection-model";
import { FormulaAutocompleteMenu } from "./FormulaAutocompleteMenu";
import { FormulaSignatureHelp } from "./FormulaSignatureHelp";
import type { FormulaAutocompleteMenuPlacement } from "./FormulaAutocompleteMenu";

const FORMULA_BAR_HEIGHT = 28;

function formatSelectionLabel(
  selection: ReturnType<typeof useSpreadsheetStore.getState>["selection"],
): string {
  if (selection.ranges.length !== 1) {
    return coordToLabel(selection.activeCell);
  }

  const bounds = getSelectionBounds(selection);
  const start = coordToLabel(bounds.topLeft);
  const end = coordToLabel(bounds.bottomRight);
  return start === end ? start : `${start}:${end}`;
}

export function FormulaBar() {
  const selection = useSpreadsheetStore((s) => s.selection);
  const editingCell = useSpreadsheetStore((s) => s.editingCell);
  const editValue = useSpreadsheetStore((s) => s.editValue);
  const activeSheetId = useSpreadsheetStore((s) => s.activeSheetId);
  const editingSheetId = useSpreadsheetStore((s) => s.editingSheetId);
  const keyboardTarget = useSpreadsheetStore((s) => s.keyboardTarget);
  const locale = useSpreadsheetStore((s) => s.locale);
  const functionLanguage = useSpreadsheetStore((s) => s.functionLanguage);
  const displayLanguage = useSpreadsheetStore((s) => s.displayLanguage);
  const dateOrderPreference = useSpreadsheetStore((s) => s.dateOrderPreference);
  const decimalSeparator = useSpreadsheetStore((s) => s.decimalSeparator);
  const namedRanges = useSpreadsheetStore((s) => s.namedRanges);
  const defineNamedRange = useSpreadsheetStore((s) => s.defineNamedRange);
  const selectNamedRange = useSpreadsheetStore((s) => s.selectNamedRange);
  const setEditValue = useSpreadsheetStore((s) => s.setEditValue);
  const editorSelectionStart = useSpreadsheetStore((s) => s.editorSelectionStart);
  const editorSelectionEnd = useSpreadsheetStore((s) => s.editorSelectionEnd);
  const setEditorSelection = useSpreadsheetStore((s) => s.setEditorSelection);
  const setFormulaAutocompleteIndex = useSpreadsheetStore((s) => s.setFormulaAutocompleteIndex);
  const applyFormulaAutocomplete = useSpreadsheetStore((s) => s.applyFormulaAutocomplete);
  const applyFormulaSignatureOption = useSpreadsheetStore((s) => s.applyFormulaSignatureOption);
  const setFormulaSignatureOptionIndex = useSpreadsheetStore((s) => s.setFormulaSignatureOptionIndex);
  const startEditing = useSpreadsheetStore((s) => s.startEditing);
  const { result: formulaAutocomplete, activeIndex: activeFormulaAutocompleteIndex } = useFormulaAutocomplete();
  const formulaSignatureHelp = useFormulaSignatureHelp();
  const activeFormulaSignatureOptionIndex = useFormulaSignatureOptionIndex(formulaSignatureHelp);
  const cellData = useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    return sheet?.cells[cellKey(s.selection.activeCell.row, s.selection.activeCell.col)];
  });

  const inputRef = useRef<HTMLTextAreaElement>(null);
  const lastKnownSelection = useRef({
    start: editorSelectionStart,
    end: editorSelectionEnd,
  });
  const skipNextSelectionSync = useRef(false);
  const [isFormulaBarFocused, setIsFormulaBarFocused] = useState(false);
  const [autocompletePlacement, setAutocompletePlacement] = useState<FormulaAutocompleteMenuPlacement | null>(null);
  const [isNameBoxFocused, setIsNameBoxFocused] = useState(false);
  const [isNameBoxInvalid, setIsNameBoxInvalid] = useState(false);
  const [nameBoxValue, setNameBoxValue] = useState(() =>
    formatSelectionLabel(useSpreadsheetStore.getState().selection),
  );

  const isCrossSheet = editingCell && editingSheetId && activeSheetId !== editingSheetId;
  const selectionLabel = useMemo(() => formatSelectionLabel(selection), [selection]);
  const matchedNamedRange = useMemo(() => {
    if (selection.ranges.length !== 1) return null;

    const bounds = getSelectionBounds(selection);
    return findNamedRangeForBounds(
      namedRanges,
      activeSheetId,
      bounds.topLeft,
      bounds.bottomRight,
    ) ?? null;
  }, [activeSheetId, namedRanges, selection]);
  const nameBoxDisplay = matchedNamedRange?.name ?? selectionLabel;
  const argumentSeparator = useMemo(
    () => resolveFormulaDialect({ locale, decimalSeparator }).argumentSeparator,
    [decimalSeparator, locale],
  );
  const displayValue = editingCell
    ? editValue
    : (cellData?.input !== ""
      ? getLocalizedCellEditorInput(
        cellData,
        locale,
        dateOrderPreference,
        decimalSeparator,
        functionLanguage,
        engine.getFormulaFunctionRegistry(),
      )
      : cellValueToClipboardText(cellData?.value ?? null));
  const isFormulaBarActive = typeof document !== "undefined" && document.activeElement === inputRef.current;
  const showSignatureHelp = keyboardTarget === "editor"
    && (isCrossSheet || isFormulaBarFocused || isFormulaBarActive);

  useEffect(() => {
    if (isNameBoxFocused) return;
    setNameBoxValue(nameBoxDisplay);
    setIsNameBoxInvalid(false);
  }, [isNameBoxFocused, nameBoxDisplay]);

  // Focus formula bar when CellEditor is hidden during cross-sheet formula editing
  useEffect(() => {
    if (isCrossSheet && inputRef.current) {
      inputRef.current.focus();
    }
  }, [isCrossSheet]);

  // Sync cursor position when formula ref is inserted
  useEffect(() => {
    const input = inputRef.current;
    if (
      input &&
      editingCell &&
      (
        editorSelectionStart !== lastKnownSelection.current.start ||
        editorSelectionEnd !== lastKnownSelection.current.end
      )
    ) {
      if (isCrossSheet || document.activeElement === inputRef.current) {
        input.focus();
        input.setSelectionRange(editorSelectionStart, editorSelectionEnd);
      }
      lastKnownSelection.current = {
        start: editorSelectionStart,
        end: editorSelectionEnd,
      };
    }
  }, [editorSelectionStart, editorSelectionEnd, editValue, editingCell, isCrossSheet]);

  const resetNameBox = () => {
    setNameBoxValue(nameBoxDisplay);
    setIsNameBoxInvalid(false);
  };

  const commitNameBoxValue = (
    nextValue: string,
    preserveInvalidState: boolean,
  ): boolean => {
    const nextName = nextValue.trim();
    if (nextName === "" || nextName === nameBoxDisplay) {
      setIsNameBoxInvalid(false);
      return true;
    }

    if (selectNamedRange(nextName)) {
      setIsNameBoxInvalid(false);
      return true;
    }

    const defined = defineNamedRange(nextName);
    if (defined) {
      setIsNameBoxInvalid(false);
      return true;
    }

    if (preserveInvalidState) {
      setIsNameBoxInvalid(true);
      return false;
    }

    resetNameBox();
    return false;
  };

  const handleCursorChange = (preserveFormulaAutocomplete: boolean = false) => {
    if (skipNextSelectionSync.current) {
      skipNextSelectionSync.current = false;
      return;
    }

    if (inputRef.current && editingCell) {
      const start = inputRef.current.selectionStart ?? editValue.length;
      const end = inputRef.current.selectionEnd ?? start;
      lastKnownSelection.current = { start, end };
      setEditorSelection(start, end, preserveFormulaAutocomplete);
    }
  };

  const applySelectionFromStore = () => {
    const input = inputRef.current;
    if (!input) return;

    input.setSelectionRange(editorSelectionStart, editorSelectionEnd);
    lastKnownSelection.current = {
      start: editorSelectionStart,
      end: editorSelectionEnd,
    };
  };

  return (
    <div
      data-testid="formula-bar"
      className="flex items-stretch border-b border-gray-300 bg-white"
      style={{ height: `${FORMULA_BAR_HEIGHT}px` }}
    >
      <input
        data-testid="active-cell-label"
        aria-label="Name box"
        aria-invalid={isNameBoxInvalid ? "true" : undefined}
        className={`h-full w-[96px] border-r bg-gray-50 px-2 text-center text-[13px] font-medium outline-none transition-colors ${
          isNameBoxInvalid ? "border-red-400 text-red-700" : "border-gray-300 focus:bg-white"
        } ${editingCell ? "cursor-default text-gray-400" : "text-gray-700"}`}
        disabled={Boolean(editingCell)}
        spellCheck={false}
        title={editingCell ? "Finish editing before naming a selection" : "Type a name for the current selection"}
        value={nameBoxValue}
        onChange={(event) => {
          setNameBoxValue(event.target.value);
          setIsNameBoxInvalid(false);
        }}
        onFocus={(event) => {
          setIsNameBoxFocused(true);
          setIsNameBoxInvalid(false);
          requestAnimationFrame(() => event.currentTarget.select());
        }}
        onBlur={(event) => {
          setIsNameBoxFocused(false);
          if (nameBoxValue !== nameBoxDisplay) {
            commitNameBoxValue(event.currentTarget.value, false);
          }
        }}
        onKeyDown={(event) => {
          if (event.key === "Enter") {
            event.preventDefault();
            if (commitNameBoxValue(event.currentTarget.value, true)) {
              event.currentTarget.blur();
            } else {
              requestAnimationFrame(() => event.currentTarget.select());
            }
            return;
          }

          if (event.key === "Escape") {
            event.preventDefault();
            resetNameBox();
            event.currentTarget.blur();
          }
        }}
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
            skipNextSelectionSync.current = true;
          }}
          onKeyUp={() => {
            handleCursorChange();
          }}
          onClick={() => {
            handleCursorChange();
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
          onKeyDown={(e) => {
            const store = useSpreadsheetStore.getState();
            if (store.handleFormulaAutocompleteKey({ key: e.key })) {
              skipNextSelectionSync.current = true;
              e.preventDefault();
              e.stopPropagation();
              return;
            }
            if (store.handleEditorKey({
              key: e.key,
              shift: e.shiftKey,
              meta: e.metaKey,
              ctrl: e.ctrlKey,
              alt: e.altKey,
            }, "formulaBar")) {
              skipNextSelectionSync.current = true;
              e.preventDefault();
              e.stopPropagation();
              return;
            }

            skipNextSelectionSync.current = false;
          }}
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
        preferredPlacement={
          autocompletePlacement === "above"
            ? "below"
            : autocompletePlacement === "below"
              ? "above"
              : null
        }
      />
    </div>
  );
}
