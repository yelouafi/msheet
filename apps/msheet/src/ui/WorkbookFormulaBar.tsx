import {CheckIcon, ChevronDownIcon, ChevronUpIcon, CloseIcon} from "./icons";
import {useMountedRef} from "./use-mounted-ref";
import {useLayoutEffect, useRef, useState, useSyncExternalStore} from "react";
import {getWorkbookFormulaBarReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookInteractionController, WorkbookInteractionResult} from "@msheet/interaction";
import {FormulaAutocompleteMenu, type FormulaAutocompleteMenuPlacement} from "./FormulaAutocompleteMenu";
import {FormulaSignatureHelp} from "./FormulaSignatureHelp";
import {FormulaBarNameBox} from "./formula-bar-name-box";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

export function WorkbookFormulaBar({session, controller, displayLanguage, onOutcome, onError, onFocusChange, returnFocusToGrid}: {
  session: WorkbookSession; controller: WorkbookInteractionController; displayLanguage?: DisplayLanguageSetting;
  onOutcome: (outcome: WorkbookInteractionResult) => void; onError: (error: unknown) => void;
  onFocusChange: (focused: boolean) => void; returnFocusToGrid: () => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), model = getWorkbookFormulaBarReadModel(snapshot);
  const {t} = getUiStrings(displayLanguage), inputRef = useRef<HTMLTextAreaElement>(null);
  const [focused, setFocused] = useState(false);
  const [placement, setPlacement] = useState<FormulaAutocompleteMenuPlacement | null>(null);
  const [expanded, setExpanded] = useState(false);
  const mounted = useMountedRef(), cancelledComposition = useRef(false);
  const composition = useRef<{edit: typeof snapshot.editing; cancelled: boolean} | null>(null);
  const [compositionText, setCompositionText] = useState<string | null>(null);
  const observe = (operation: Promise<WorkbookInteractionResult>, restore = false) => {
    void operation.then(result => {
      if (!mounted.current) return;
      onOutcome(result);
      const active = document.activeElement;
      if (restore && !session.snapshot().editing && (active === document.body || active === inputRef.current
        || active instanceof HTMLButtonElement && inputRef.current?.parentElement?.contains(active))) returnFocusToGrid();
    }).catch(error => {if (mounted.current) onError(error);});
  };
  useLayoutEffect(() => {
    const input = inputRef.current, edit = snapshot.editing;
    if (composition.current && composition.current.edit !== edit) {composition.current.cancelled = true; setCompositionText(null);}
    if (input && edit && !composition.current && document.activeElement === input)
      input.setSelectionRange(edit.selectionStart, edit.selectionEnd);
  }, [snapshot.editing]);
  const update = (input: HTMLTextAreaElement) => observe(controller.dispatch({kind: "editInput", input: input.value,
    selectionStart: input.selectionStart, selectionEnd: input.selectionEnd}));
  // A handled key can publish new text before React reports the old DOM caret.
  const syncSelection = () => {
    const input = inputRef.current, edit = session.snapshot().editing;
    if (composition.current && composition.current.edit !== edit) {composition.current.cancelled = true; setCompositionText(null);}
    if (input && document.activeElement === input && edit && input.value === edit.input && !composition.current && (input.selectionStart !== edit.selectionStart || input.selectionEnd !== edit.selectionEnd))
      observe(controller.dispatch({kind: "editSelection", start: input.selectionStart, end: input.selectionEnd}));
  };
  const assist = model.assist.status === "available" ? model.assist : null;
  return <><div className="flex shrink-0 items-stretch border-b border-border-strong bg-surface" data-testid="workbook-formula-bar" style={{height: expanded ? 96 : 32}}>
    <FormulaBarNameBox commitNameBoxValue={value => session.commitNameBoxValue(value)} isEditing={model.editing} nameBoxDisplay={model.nameBox.label}
      returnFocusToGrid={returnFocusToGrid} />
    <span className="px-1 pt-1 text-sm italic text-fg-muted">fx</span>
    <textarea aria-label="Formula bar" ref={inputRef} value={compositionText ?? model.input} readOnly={model.readOnly}
      className="min-w-0 flex-1 resize-none px-1 py-1 text-sm outline-none" spellCheck={false}
      onFocus={() => {setFocused(true); onFocusChange(true); if (!session.snapshot().editing) observe(controller.dispatch({kind: "beginEdit"}));}}
      onBlur={() => {setFocused(false); onFocusChange(false);}}
      onChange={event => {
        const native = event.nativeEvent as InputEvent;
        if (composition.current?.cancelled || cancelledComposition.current && (native.isComposing || native.inputType === "insertCompositionText" || native.inputType === "insertFromComposition")) {
          event.currentTarget.value = model.input; return;
        }
        if (composition.current) setCompositionText(event.currentTarget.value);
        else {cancelledComposition.current = false; update(event.currentTarget);}
      }}
      onCompositionStart={event => {cancelledComposition.current = false; composition.current = {edit: snapshot.editing, cancelled: false}; setCompositionText(event.currentTarget.value);}}
      onCompositionEnd={event => {
        const current = composition.current; composition.current = null; setCompositionText(null);
        if (current && !current.cancelled && current.edit === session.snapshot().editing) update(event.currentTarget);
        else {cancelledComposition.current = true; event.currentTarget.value = model.input;}
      }}
      onSelect={syncSelection} onClick={syncSelection}
      onKeyDown={event => {
        if (composition.current || event.nativeEvent.isComposing || event.keyCode === 229) return;
        const operation = controller.handleEditorKey({key: event.key, shift: event.shiftKey, ctrl: event.ctrlKey, meta: event.metaKey, alt: event.altKey}, "formulaBar");
        if (operation) {event.preventDefault(); observe(operation, true);}
      }} />
    {model.editing ? <>
      <button type="button" className="px-2" aria-label={t("formulaBar.cancel")} title={t("formulaBar.cancel")} onMouseDown={event => event.preventDefault()}
        onClick={() => observe(controller.dispatch({kind: "cancelEdit"}), true)}><CloseIcon /></button>
      <button type="button" className="px-2 text-accent" aria-label={t("formulaBar.accept")} title={t("formulaBar.accept")} onMouseDown={event => event.preventDefault()}
        onClick={() => observe(controller.dispatch({kind: "commitEdit"}), true)}><CheckIcon /></button>
    </> : null}
    <button type="button" className="px-2" aria-label={t(expanded ? "formulaBar.collapse" : "formulaBar.expand")} title={t(expanded ? "formulaBar.collapse" : "formulaBar.expand")} aria-pressed={expanded}
      onMouseDown={event => event.preventDefault()} onClick={() => setExpanded(value => !value)}>{expanded ? <ChevronUpIcon /> : <ChevronDownIcon />}</button>
  </div>
    <FormulaSignatureHelp anchorRef={inputRef} help={assist?.result.signature ?? null} activeOptionIndex={assist?.signatureOptionIndex ?? -1}
      argumentSeparator={model.argumentSeparator} preferredPlacement={placement} visible={focused && compositionText === null} displayLanguage={displayLanguage}
      onHoverOption={index => observe(controller.dispatch({kind: "formulaAssistHover", menu: "signature", index}))}
      onSelectOption={value => observe(controller.dispatch({kind: "formulaSignatureOption", value}))} />
    <FormulaAutocompleteMenu anchorRef={inputRef} result={assist?.result.autocomplete ?? null} activeIndex={assist?.autocompleteIndex ?? -1}
      visible={focused && compositionText === null} displayLanguage={displayLanguage} onPlacementChange={setPlacement}
      onHover={index => observe(controller.dispatch({kind: "formulaAssistHover", menu: "autocomplete", index}))}
      onSelect={index => {const suggestion = assist?.result.autocomplete?.suggestions[index];
        if (suggestion) observe(controller.dispatch({kind: "formulaCompletion", key: suggestion.key}));}} />
  </>;
}
