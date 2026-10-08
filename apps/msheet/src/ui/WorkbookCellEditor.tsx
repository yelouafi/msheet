import { useLayoutEffect, useRef, useState } from "react";
import type { WorkbookSessionSnapshot } from "./spreadsheet-ui-session";
import type { WorkbookInteractionController, WorkbookInteractionResult } from "@msheet/interaction";
import type { createWorkbookGridFrame } from "@msheet/renderer";
import { createMeasuredGridCellEditorViewModel } from "@msheet/renderer";
import { CellEditorSurface } from "./cell-editor-surface";
import { handleWorkbookTextPasteEvent } from "./workbook-text-paste-event";

import { FormulaAutocompleteMenu, type FormulaAutocompleteMenuPlacement } from "./FormulaAutocompleteMenu";
import { FormulaSignatureHelp } from "./FormulaSignatureHelp";
import type { DisplayLanguageSetting } from "./display-language";

interface WorkbookCellEditorProps {
  model: ReturnType<typeof createWorkbookGridFrame>["editor"];
  edit: WorkbookSessionSnapshot["editing"];
  controller: WorkbookInteractionController;
  focus?: boolean;
  displayLanguage?: DisplayLanguageSetting;
  onOutcome(outcome: WorkbookInteractionResult): void;
  onError(error: unknown): void;
  returnFocusToGrid(): void;
}

/** DOM editing mechanics over captured session state and renderer placement. */
export function WorkbookCellEditor({model, edit, controller, focus = true, displayLanguage, onOutcome, onError, returnFocusToGrid}: WorkbookCellEditorProps) {
  const [focused, setFocused] = useState(false);
  const [placement, setPlacement] = useState<FormulaAutocompleteMenuPlacement | null>(null);
  const inputRef = useRef<HTMLTextAreaElement | null>(null);
  const composition = useRef<{edit: typeof edit; cancelled: boolean} | null>(null);
  const cancelledComposition = useRef(false);
  const handledKey = useRef(false);
  const [compositionText, setCompositionText] = useState<string | null>(null);
  const [measurement, setMeasurement] = useState<{id: string; width: number; height: number} | null>(null);
  useLayoutEffect(() => {
    if (model && focus && inputRef.current && document.activeElement !== inputRef.current)
      inputRef.current.focus({preventScroll: true});
  }, [model?.id, focus]);
  useLayoutEffect(() => {
    const input = inputRef.current;
    if (!input || !model) {setMeasurement(null); return;}
    const previousStyle = input.style.cssText;
    let width: number, height: number;
    try {
      Object.assign(input.style, {width: "0px", height: "0px", minWidth: "0px", minHeight: "0px", padding: "0px", borderWidth: "0px"});
      width = input.scrollWidth; height = input.scrollHeight;
    } finally {input.style.cssText = previousStyle;}
    setMeasurement(previous => previous?.id === model.id && previous.width === width && previous.height === height
      ? previous : {id: model.id, width, height});
  }, [model, edit?.input, compositionText]);
  useLayoutEffect(() => {
    if (composition.current && composition.current.edit !== edit) {
      composition.current.cancelled = true; setCompositionText(null);
    }
    const input = inputRef.current;
    // Updating selection in an unfocused textarea can transfer focus in WebKit.
    // The formula bar owns its own selection while it is the active editor.
    if (!input || !edit || !model || composition.current || document.activeElement !== input) return;
    if (input.selectionStart !== edit.selectionStart || input.selectionEnd !== edit.selectionEnd)
      input.setSelectionRange(edit.selectionStart, edit.selectionEnd);
  }, [edit, model?.id, compositionText, focused]);
  if (!model || !edit) return null;
  const measured = createMeasuredGridCellEditorViewModel(model, measurement?.id === model.id ? measurement : null);
  const observe = (operation: Promise<WorkbookInteractionResult>, restoreFocus = false) => {
    const input = inputRef.current;
    void operation.then(outcome => {
      onOutcome(outcome);
      if (restoreFocus && controller.getState().keyboardTarget === "grid"
        && (document.activeElement === input || document.activeElement === document.body)) returnFocusToGrid();
    }).catch(onError);
  };
  const updateInput = (input: HTMLTextAreaElement) => observe(controller.dispatch({kind: "editInput", input: input.value,
    selectionStart: input.selectionStart, selectionEnd: input.selectionEnd}));
  // A handled key can publish new text before React reports the old DOM caret.
  const syncSelection = () => {
    const input = inputRef.current;
    if (input && document.activeElement === input && input.value === edit.input && !composition.current && edit.status === "editing"
      && (input.selectionStart !== edit.selectionStart || input.selectionEnd !== edit.selectionEnd))
      observe(controller.dispatch({kind: "editSelection", start: input.selectionStart, end: input.selectionEnd}));
  };
  const assistVisible = measured.visible && focused && focus && compositionText === null && edit.status === "editing";
  return <><CellEditorSurface inputRef={inputRef} editValue={compositionText ?? edit.input} readOnly={edit.status !== "editing"}
    cellWidth={model.cellWidth} cellHeight={model.cellHeight} editorWidth={measured.width} editorHeight={measured.height} borderWidth={measured.borderWidth}
    editorContainerStyle={{left: measured.rect.left, top: measured.rect.top, width: measured.width, height: measured.height, clipPath: measured.clipPath}}
    editorTextStyle={measured.textStyle} textColor={model.textColor}
    formulaRefTextSegments={compositionText === null ? model.formulaAssist.refTextSegments : []}
    onChange={event => {
      const native = event.nativeEvent as InputEvent;
      if (composition.current?.cancelled || cancelledComposition.current
        && (native.isComposing || native.inputType === "insertCompositionText" || native.inputType === "insertFromComposition")) {
        event.currentTarget.value = edit.input;
        event.currentTarget.setSelectionRange(edit.selectionStart, edit.selectionEnd);
        return;
      }
      if (composition.current) setCompositionText(event.currentTarget.value);
      else {cancelledComposition.current = false; updateInput(event.currentTarget);}
    }}
    onCompositionStart={event => {cancelledComposition.current = false; composition.current = {edit, cancelled: false}; setCompositionText(event.currentTarget.value);}}
    onCompositionEnd={event => {
      const current = composition.current; composition.current = null; setCompositionText(null);
      if (current && !current.cancelled && current.edit === edit) updateInput(event.currentTarget);
      else {
        cancelledComposition.current = true;
        event.currentTarget.value = edit.input;
        event.currentTarget.setSelectionRange(edit.selectionStart, edit.selectionEnd);
      }
    }}
    onSelect={syncSelection} onClick={syncSelection} onKeyUp={() => {if (handledKey.current) handledKey.current = false; else syncSelection();}}
    onFocus={() => {setFocused(true); if (controller.getState().keyboardTarget !== "editor") observe(controller.dispatch({kind: "keyboardTarget", target: "editor"}));}}
    onBlur={() => {setFocused(false);}}
    onPointerDown={event => event.stopPropagation()}
    onPaste={event => {if (!composition.current) {const operation = handleWorkbookTextPasteEvent(event, controller, "cell"); if (operation) observe(operation);}}}
    onKeyDown={event => {
      handledKey.current = false;
      if (composition.current || event.nativeEvent.isComposing || event.keyCode === 229) return;
      const operation = controller.handleEditorKey({key: event.key, shift: event.shiftKey, meta: event.metaKey, ctrl: event.ctrlKey, alt: event.altKey}, "cell");
      if (operation) {handledKey.current = true; event.preventDefault(); event.stopPropagation(); observe(operation, true);}
    }} />
    <FormulaAutocompleteMenu anchorRef={inputRef} result={model.formulaAssist.autocomplete.result}
      activeIndex={model.formulaAssist.autocomplete.activeIndex} visible={assistVisible} displayLanguage={displayLanguage}
      onPlacementChange={setPlacement}
      onHover={index => observe(controller.dispatch({kind: "formulaAssistHover", menu: "autocomplete", index}))}
      onSelect={index => {
        const suggestion = model.formulaAssist.autocomplete.result?.suggestions[index];
        if (suggestion) observe(controller.dispatch({kind: "formulaCompletion", key: suggestion.key}));
      }} />
    <FormulaSignatureHelp anchorRef={inputRef} help={model.formulaAssist.signatureHelp.result}
      visible={assistVisible} preferredPlacement={placement} displayLanguage={displayLanguage}
      argumentSeparator={model.formulaAssist.argumentSeparator} activeOptionIndex={model.formulaAssist.signatureHelp.activeOptionIndex}
      onHoverOption={index => observe(controller.dispatch({kind: "formulaAssistHover", menu: "signature", index}))}
      onSelectOption={value => observe(controller.dispatch({kind: "formulaSignatureOption", value}))} />
    </>;
}
