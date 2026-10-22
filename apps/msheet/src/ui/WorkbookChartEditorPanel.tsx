import {useEffect, useMemo, useRef, useState, useSyncExternalStore} from "react";
import {createWorkbookChartEditor, type WorkbookSession} from "./spreadsheet-ui-session";
import {ChartEditorPanelView, type ChartEditorPanelModel} from "./ChartEditorPanelView";
import type {DisplayLanguageSetting} from "./display-language";

export function WorkbookChartEditorPanel({session, objectId, displayLanguage, onClose, onTargetLost, onCollapse, returnFocusToGrid}: {
  session: WorkbookSession; objectId: string; displayLanguage?: DisplayLanguageSetting;
  onClose: () => void;
  /** The chart is gone (deleted, undone, or its sheet hidden). Defaults to `onClose`. */
  onTargetLost?: () => void;
  onCollapse?: () => void; returnFocusToGrid: () => void;
}) {
  useSyncExternalStore(session.subscribe, session.snapshot);
  const [binding, setBinding] = useState<{session: WorkbookSession; editor: ReturnType<typeof createWorkbookChartEditor>}>();
  const editor = binding?.session === session ? binding.editor : undefined;
  const closeRef = useRef(onClose); closeRef.current = onClose;
  const lostRef = useRef(onTargetLost ?? onClose); lostRef.current = onTargetLost ?? onClose;
  useEffect(() => {
    const next = createWorkbookChartEditor(session, objectId); setBinding({session, editor: next});
    return () => next.dispose();
  }, [session, objectId]);
  const commands = useMemo(() => editor ? {...editor.commands,
    close: () => {if (!editor.commands.close()) return false; closeRef.current(); return true;},
  } satisfies ChartEditorPanelModel["actions"] : null, [editor]);
  const selectionService = useMemo(() => editor ? {
    capture: () => {const capture = editor.captureSelection(); return {...capture,
      ranges: capture.ranges.map(range => ({start: {...range.start}, end: {...range.end}}))};},
    restore: editor.restoreSelection,
  } : null, [editor]);
  const current = editor?.objectId === objectId, model = current ? editor.read() : null;
  useEffect(() => {if (current && !model) lostRef.current();}, [current, model === null]);
  if (!current || !editor || !commands || !selectionService || !model) return null;
  return <ChartEditorPanelView key={objectId} model={{actions: commands, viewModel: model, referenceCommands: editor.referenceCommands}}
    selection={editor.commands.getCurrentSelection()} selectionService={selectionService} displayLanguage={displayLanguage}
    onCollapse={onCollapse ?? (() => {commands.close(); returnFocusToGrid();})} returnFocusToGrid={returnFocusToGrid} />;
}
