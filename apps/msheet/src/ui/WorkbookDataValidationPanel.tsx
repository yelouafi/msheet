import {useEffect, useState} from "react";
import {createWorkbookDataValidationEditor, type WorkbookRangeTargetTracker, type WorkbookSession} from "./spreadsheet-ui-session";
import type {DisplayLanguageSetting} from "./display-language";
import {useFocusedExternalModel} from "./use-focused-external-model";
import {DataValidationPanelView} from "./DataValidationPanelView";

/**
 * The data validation inspector panel for the selection its command captured (`capture`, owned by the workspace, so
 * the target is the one selected when the command ran even though this module loads lazily), re-captured by "Use
 * current selection". A lost target stays open as "#REF!" with its draft.
 */
export function WorkbookDataValidationPanel({session, capture, displayLanguage, onClose, onCancel, onCollapse, onNotice, returnFocusToGrid}: {
  session: WorkbookSession; capture?: WorkbookRangeTargetTracker; displayLanguage?: DisplayLanguageSetting;
  onClose(): void; onCancel(): void; onCollapse(): void; onNotice(text: string): void; returnFocusToGrid(): void;
}) {
  const [editor, setEditor] = useState<ReturnType<typeof createWorkbookDataValidationEditor>>();
  // A re-capture changes the editor's target without a session publication: render it.
  const [, setCaptures] = useState(0);
  useEffect(() => {
    const next = createWorkbookDataValidationEditor(session, capture);
    setEditor(next);
    return () => next.dispose();
  }, [session, capture]);
  const model = useFocusedExternalModel(session.subscribe, () => editor?.read() ?? null);
  if (!editor || !model) return null;
  return <DataValidationPanelView displayLanguage={displayLanguage} viewModel={model} picker={session}
    actions={{referenceSourceFromText: editor.referenceSourceFromText, sourceRangeFromPick: editor.sourceRangeFromPick, dispatchCommand: editor.dispatchCommand,
      recapture: () => {const captured = editor.recapture(); if (captured) setCaptures(count => count + 1); return captured;},
      currentRevision: () => session.snapshot().workbook.revision}}
    onClose={onClose} onCancel={onCancel} onCollapse={onCollapse} onNotice={onNotice} returnFocusToGrid={returnFocusToGrid} />;
}
