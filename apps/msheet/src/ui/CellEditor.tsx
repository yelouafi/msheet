import { useEffect, useRef, useState } from "react";
import { getEffectiveCellData } from "@msheet/conditional-formatting";
import { resolveFormulaDialect } from "@msheet/workbook/formula/dialect";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { buildConditionalFormatEvaluationOptions } from "../store/conditional-format-evaluation";
import {
  useFormulaAutocomplete,
  useFormulaRefs,
  useFormulaSignatureHelp,
  useFormulaSignatureOptionIndex,
} from "../store/selectors";
import { getFormulaInputParts } from "@msheet/workbook/formula/input";
import type { FormulaRef } from "@msheet/workbook/formula/ref-highlight";
import {
  getBoundsLayoutRect,
  type GridLayoutMetrics,
} from "@msheet/workbook/layout";
import { getMergeBounds } from "@msheet/workbook/merge-model";
import {
  CELL_EDITOR_BORDER_WIDTH,
  getCellFontFamily,
  getCellLineHeight,
  getCellFontStyle,
  getCellFontWeight,
  getCellTextSize,
  getCellTextAlign,
  getCellTextDecorationLine,
  getCellVerticalAlign,
  getEditorTextInsets,
  getEditorVerticalInsets,
} from "./cell-text-layout";
import {
  FormulaAutocompleteMenu,
  type FormulaAutocompleteMenuPlacement,
} from "./FormulaAutocompleteMenu";
import { FormulaSignatureHelp } from "./FormulaSignatureHelp";
import { rectToStyle } from "./layout/sheet-layout";

function buildColoredSegments(editValue: string, refs: FormulaRef[]): { text: string; color?: string }[] {
  const formula = getFormulaInputParts(editValue);
  if (!formula || refs.length === 0) {
    return [{ text: editValue }];
  }

  const segments: { text: string; color?: string }[] = [];
  const body = formula.expression;
  let pos = 0;

  if (formula.prefixIndex > 0) {
    segments.push({ text: editValue.slice(0, formula.prefixIndex) });
  }
  segments.push({ text: formula.prefix });

  for (const ref of refs) {
    if (ref.start > pos) {
      segments.push({ text: body.slice(pos, ref.start) });
    }
    segments.push({ text: ref.label, color: ref.color });
    pos = ref.end;
  }
  if (pos < body.length) {
    segments.push({ text: body.slice(pos) });
  }

  return segments;
}

interface CellEditorProps {
  layout: GridLayoutMetrics;
}

export function CellEditor({ layout }: CellEditorProps) {
  const editingCell = useSpreadsheetStore((s) => s.editingCell);
  const editValue = useSpreadsheetStore((s) => s.editValue);
  const setEditValue = useSpreadsheetStore((s) => s.setEditValue);
  const editorSelectionStart = useSpreadsheetStore((s) => s.editorSelectionStart);
  const editorSelectionEnd = useSpreadsheetStore((s) => s.editorSelectionEnd);
  const setEditorSelection = useSpreadsheetStore((s) => s.setEditorSelection);
  const commitEdit = useSpreadsheetStore((s) => s.commitEdit);
  const activeSheetId = useSpreadsheetStore((s) => s.activeSheetId);
  const editingSheetId = useSpreadsheetStore((s) => s.editingSheetId);
  const keyboardTarget = useSpreadsheetStore((s) => s.keyboardTarget);
  const locale = useSpreadsheetStore((s) => s.locale);
  const displayLanguage = useSpreadsheetStore((s) => s.displayLanguage);
  const dateOrderPreference = useSpreadsheetStore((s) => s.dateOrderPreference);
  const decimalSeparator = useSpreadsheetStore((s) => s.decimalSeparator);
  const thousandsSeparator = useSpreadsheetStore((s) => s.thousandsSeparator);
  const sheets = useSpreadsheetStore((s) => s.sheets);
  const sheetOrder = useSpreadsheetStore((s) => s.sheetOrder);
  const namedRanges = useSpreadsheetStore((s) => s.namedRanges);
  const setFormulaAutocompleteIndex = useSpreadsheetStore((s) => s.setFormulaAutocompleteIndex);
  const applyFormulaAutocomplete = useSpreadsheetStore((s) => s.applyFormulaAutocomplete);
  const applyFormulaSignatureOption = useSpreadsheetStore((s) => s.applyFormulaSignatureOption);
  const setFormulaSignatureOptionIndex = useSpreadsheetStore((s) => s.setFormulaSignatureOptionIndex);
  const formulaRefs = useFormulaRefs();
  const { result: formulaAutocomplete, activeIndex: activeFormulaAutocompleteIndex } = useFormulaAutocomplete();
  const formulaSignatureHelp = useFormulaSignatureHelp();
  const activeFormulaSignatureOptionIndex = useFormulaSignatureOptionIndex(formulaSignatureHelp);
  const inputRef = useRef<HTMLTextAreaElement>(null);
  const [measuredHeight, setMeasuredHeight] = useState<number | null>(null);
  const [measuredWidth, setMeasuredWidth] = useState<number | null>(null);
  const [isEditorFocused, setIsEditorFocused] = useState(false);
  const [autocompletePlacement, setAutocompletePlacement] = useState<FormulaAutocompleteMenuPlacement | null>(null);
  const lastKnownSelection = useRef({
    start: editorSelectionStart,
    end: editorSelectionEnd,
  });
  const skipNextSelectionSync = useRef(false);
  const isVisible = editingCell !== null && activeSheetId === editingSheetId;
  const sheet = isVisible ? sheets[activeSheetId] : null;
  const bounds = sheet && editingCell ? getMergeBounds(sheet, editingCell) : null;
  const cell = sheet && editingCell
    ? getEffectiveCellData(sheet, editingCell, buildConditionalFormatEvaluationOptions({
        sheets,
        sheetOrder,
        namedRanges,
        locale,
        dateOrderPreference,
        decimalSeparator,
        thousandsSeparator,
      }))
    : undefined;
  const rect = bounds ? getBoundsLayoutRect(layout, bounds) : null;
  const cellWidth = rect?.width ?? 0;
  const cellHeight = rect?.height ?? 0;
  const editorWidth = Math.max(cellWidth, measuredWidth ?? cellWidth);
  const editorHeight = Math.max(cellHeight, measuredHeight ?? cellHeight);
  const align = getCellTextAlign(cell);
  const verticalAlign = getCellVerticalAlign(cell);
  const fontSize = getCellTextSize(cell);
  const lineHeight = getCellLineHeight(cell);
  const [measuredContentHeight, setMeasuredContentHeight] = useState(lineHeight);
  const textInsets = getEditorTextInsets();
  const verticalInsets = getEditorVerticalInsets(cellHeight, measuredContentHeight, verticalAlign);
  const editorTextStyle = {
    fontFamily: getCellFontFamily(cell),
    fontSize: `${fontSize}px`,
    fontStyle: getCellFontStyle(cell),
    fontWeight: `${getCellFontWeight(cell)}`,
    textDecorationLine: getCellTextDecorationLine(cell),
    lineHeight: `${lineHeight}px`,
    textAlign: align,
    whiteSpace: "pre",
    paddingLeft: `${textInsets.x}px`,
    paddingRight: `${textInsets.x}px`,
    paddingTop: `${verticalInsets.top}px`,
    paddingBottom: `${verticalInsets.bottom}px`,
  } as const;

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

  useEffect(() => {
    const input = inputRef.current;
    if (
      input &&
      editingCell &&
      activeSheetId === editingSheetId &&
      (
        editorSelectionStart !== lastKnownSelection.current.start ||
        editorSelectionEnd !== lastKnownSelection.current.end
      )
    ) {
      // Only update cursor if CellEditor already has focus (don't steal from formula bar)
      if (document.activeElement === input) {
        input.setSelectionRange(editorSelectionStart, editorSelectionEnd);
      }
      lastKnownSelection.current = {
        start: editorSelectionStart,
        end: editorSelectionEnd,
      };
    }
  }, [editorSelectionStart, editorSelectionEnd, editingCell, activeSheetId, editingSheetId]);

  // Hide in-cell editor when viewing a different sheet during cross-sheet formula editing
  if (!editingCell || activeSheetId !== editingSheetId || !sheet || !bounds || !rect) return null;

  const syncSelectionToStore = (preserveFormulaAutocomplete: boolean = false) => {
    if (skipNextSelectionSync.current) {
      skipNextSelectionSync.current = false;
      return;
    }

    if (inputRef.current) {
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

  const hasColoredRefs = formulaRefs.length > 0;
  const segments = hasColoredRefs ? buildColoredSegments(editValue, formulaRefs) : [];
  const isFormulaBarActive = typeof document !== "undefined"
    && document.activeElement instanceof HTMLTextAreaElement
    && document.activeElement.getAttribute("aria-label") === "Formula bar";
  const showAutocompleteMenu = keyboardTarget === "editor"
    && !isFormulaBarActive
    && (isEditorFocused || Boolean(formulaAutocomplete));
  const showSignatureHelp = keyboardTarget === "editor" && !isFormulaBarActive;
  const argumentSeparator = resolveFormulaDialect({ locale, decimalSeparator }).argumentSeparator;

  return (
    <>
      <div
        className="absolute z-10"
        style={{
          ...rectToStyle({
            ...rect,
            width: editorWidth,
            height: editorHeight,
          }),
        }}
      >
        {/* Colored text overlay — visible but non-interactive */}
        {hasColoredRefs && (
          <div
            aria-hidden="true"
            className="absolute inset-0 pointer-events-none overflow-hidden whitespace-pre"
            style={{
              ...editorTextStyle,
              boxSizing: "border-box",
              border: `${CELL_EDITOR_BORDER_WIDTH}px solid #2563eb`,
              color: cell?.format?.textColor ?? "#000",
              backgroundColor: "white",
            }}
          >
            {segments.map((seg, i) => (
              <span key={i} style={{ color: seg.color ?? (cell?.format?.textColor ?? "#000") }}>
                {seg.text}
              </span>
            ))}
          </div>
        )}
        {/* Actual input — transparent text when overlay is active */}
        <textarea
          ref={inputRef}
          aria-label="Cell editor"
          wrap="off"
          className="absolute left-0 top-0 resize-none overflow-hidden whitespace-pre outline-none"
          rows={1}
          spellCheck={false}
          style={{
            ...editorTextStyle,
            border: `${CELL_EDITOR_BORDER_WIDTH}px solid #2563eb`,
            boxSizing: "border-box",
            minWidth: `${cellWidth}px`,
            width: `${editorWidth}px`,
            minHeight: `${cellHeight}px`,
            height: `${editorHeight}px`,
            color: hasColoredRefs ? "transparent" : (cell?.format?.textColor ?? "#000"),
            caretColor: cell?.format?.textColor ?? "#000",
            backgroundColor: hasColoredRefs ? "transparent" : "white",
          }}
          value={editValue}
          onChange={(e) => {
            const nextValue = e.target.value;
            const nextStart = e.target.selectionStart ?? nextValue.length;
            const nextEnd = e.target.selectionEnd ?? nextStart;

            setEditValue(nextValue);
            setEditorSelection(nextStart, nextEnd, true);
            setFormulaAutocompleteIndex(0);
            skipNextSelectionSync.current = true;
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
            }, "cell")) {
              skipNextSelectionSync.current = true;
              e.preventDefault();
              e.stopPropagation();
              return;
            }

            skipNextSelectionSync.current = false;
          }}
          onBlur={() => {
            setIsEditorFocused(false);
            setTimeout(() => {
              const s = useSpreadsheetStore.getState();
              if (!s.editingCell) return;
              if (s.isFormulaMode()) return;
              commitEdit();
            }, 150);
          }}
        />
      </div>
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
        preferredPlacement={
          autocompletePlacement === "above"
            ? "below"
            : autocompletePlacement === "below"
              ? "above"
              : null
        }
      />
    </>
  );
}
