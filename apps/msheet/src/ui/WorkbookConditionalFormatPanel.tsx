import {useFocusedExternalModel} from "./use-focused-external-model";
import {useEffect, useRef, useState} from "react";
import {createWorkbookConditionalFormatEditor, type WorkbookSession} from "./spreadsheet-ui-session";
import type {DisplayLanguageSetting} from "./display-language";
import {ConditionalFormatPanelContent, type ConditionalFormatPanelContentProps} from "./ConditionalFormatPanelContent";

export function WorkbookConditionalFormatPanel({session, displayLanguage, onClose, onTargetLost = onClose, onCollapse = onClose, onError}: {
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting; onClose: () => void;
  /** The panel's worksheet is gone (deleted, hidden, or removed by undo). Defaults to `onClose`. */
  onTargetLost?: () => void;
  onCollapse?: () => void; onError: (error: unknown) => void;
}) {
  const [editor, setEditor] = useState<ReturnType<typeof createWorkbookConditionalFormatEditor>>();
  const [pending, setPending] = useState(false), [error, setError] = useState<string>();
  const busy = useRef(false), active = useRef(true), lifetime = useRef(0), lost = useRef(onTargetLost);
  lost.current = onTargetLost;
  useEffect(() => {
    active.current = true; lifetime.current++; busy.current = false; setPending(false); setError(undefined);
    const next = createWorkbookConditionalFormatEditor(session); setEditor(next);
    return () => {active.current = false; lifetime.current++; next.dispose();};
  }, [session]);
  const model = useFocusedExternalModel(session.subscribe, () => editor?.readPanel() ?? null);
  const unavailable = editor && !model;
  useEffect(() => {if (unavailable) lost.current();}, [unavailable]);
  if (!editor || unavailable) return null;
  if (!model) return null;
  const run = async (operation: () => Promise<boolean>) => {
    if (busy.current) return false;
    const capturedLifetime = lifetime.current;
    const current = () => active.current && capturedLifetime === lifetime.current;
    busy.current = true; setPending(true); setError(undefined);
    try {return await operation();}
    catch (failure) {if (current()) {setError(failure instanceof Error ? failure.message : String(failure)); onError(failure);} return false;}
    finally {if (current()) {busy.current = false; setPending(false);}}
  };
  const dispatch: ConditionalFormatPanelContentProps["ruleCommandModel"]["actions"]["dispatchCommand"] = command =>
    run(() => editor.dispatchRuleCommand(command));
  const actions: ConditionalFormatPanelContentProps["ruleCommandModel"]["actions"] = {
    dispatchCommand: dispatch,
    addConditionalFormatRule: (condition, format, ranges, stopIfTrue, scope) => dispatch({kind: "addConditionalFormatRule", condition, format, ranges, stopIfTrue, scope}),
    updateConditionalFormatRule: (ruleId, condition, format, ranges, stopIfTrue, scope) => dispatch({kind: "updateConditionalFormatRule", ruleId, condition, format, ranges, stopIfTrue, scope}),
    deleteConditionalFormatRule: ruleId => dispatch({kind: "deleteConditionalFormatRule", ruleId}),
    duplicateConditionalFormatRule: ruleId => dispatch({kind: "duplicateConditionalFormatRule", ruleId}),
    moveConditionalFormatRule: (ruleId, direction) => dispatch({kind: "moveConditionalFormatRule", ruleId, direction}),
    clearAllConditionalFormatRules: () => dispatch({kind: "clearAllConditionalFormatRules"}),
    clearSelectedConditionalFormatRules: () => dispatch({kind: "clearSelectedConditionalFormatRules"}),
  };
  return <ConditionalFormatPanelContent onClose={onClose} onCollapse={onCollapse} displayLanguage={displayLanguage}
    enabled={model.enabled} pending={pending} error={error} owner={{sheetId: editor.sheetId, sheetName: model.sheetName}}
    panelModel={{readModel: {allRules: model.allRules, customColors: [...model.customColors],
      formatSettings: model.formatSettings, pivotScopeOption: model.pivotScopeOption, rangeSeparator: model.rangeSeparator}}}
    selectionStore={editor}
    picker={session}
    conditionalFormatSession={editor}
    ruleCommandModel={{actions, customColorCommands:{
      createRememberCustomColorCommand: color => ({kind: "rememberCustomColor", color}),
      dispatchCommand: command => {void run(() => editor.rememberColor(command.color)); return true;},
    }}} />;
}
