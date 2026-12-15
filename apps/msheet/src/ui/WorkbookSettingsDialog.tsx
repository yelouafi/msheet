import {useRef, useState} from "react";
import type {WorkbookSession} from "./spreadsheet-ui-session";
import type {DisplayLanguageSetting} from "./display-language";
import {SettingsModalView} from "./SettingsModalView";
import {useSessionSubmit} from "./kit/use-session-submit";
import {workbookRegionalSettings, type WorkbookRegionalSettings} from "../browser-persistence/default-workbook-settings";

export function WorkbookSettingsDialog({session, displayLanguage = "", onDisplayLanguageChange, onSaveDefaultWorkbookSettings, onClose, returnFocusToGrid, onError}: {
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting;
  onDisplayLanguageChange: (language: DisplayLanguageSetting) => void;
  /** Without it the dialog offers no "use for new and imported workbooks" choice. */
  onSaveDefaultWorkbookSettings?: (settings: WorkbookRegionalSettings) => void;
  onClose: () => void; returnFocusToGrid: () => void; onError: (error: unknown) => void;
}) {
  const [initialSettings] = useState(() => session.snapshot().workbook.settings);
  const submission = useSessionSubmit({onError}), closed = useRef(false);
  // The default is what the workbook now holds (canonical, validated), never the draft; it is a browser
  // preference, so it adds no workbook history entry. A rejected save, or a pending one discarded by
  // Cancel/close, saves no default either.
  const applied = (language: DisplayLanguageSetting, saveAsDefault: boolean) => {
    if (saveAsDefault) onSaveDefaultWorkbookSettings?.(workbookRegionalSettings(session.snapshot().workbook.settings));
    onDisplayLanguageChange(language);
  };
  return <SettingsModalView initialSettings={initialSettings} initialDisplayLanguage={displayLanguage}
    canSaveAsDefault={onSaveDefaultWorkbookSettings !== undefined}
    returnFocusToGrid={returnFocusToGrid} onClose={() => {closed.current = true; onClose();}} pending={submission.busy} error={submission.error}
    onSave={(settings, language, saveAsDefault) => {
      if (submission.isBusy()) return false;
      if (settings === initialSettings) {applied(language, saveAsDefault); return true;}
      return submission.run(() => session.execute({kind: "workbook.setSettings", settings})).then(result => {
        // Ignored (already saving), failed (the error is shown), or the dialog closed or unmounted meanwhile.
        if (!result || closed.current) return false;
        if (result.status === "rejected") {submission.setError(result.message); return false;}
        applied(language, saveAsDefault);
        return true;
      });
    }} />;
}
