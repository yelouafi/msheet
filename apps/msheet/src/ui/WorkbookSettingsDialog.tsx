import {useRef, useState} from "react";
import type {WorkbookSession} from "./spreadsheet-ui-session";
import type {DisplayLanguageSetting} from "./display-language";
import {SettingsModalView} from "./SettingsModalView";
import {useSessionSubmit} from "./kit/use-session-submit";

export function WorkbookSettingsDialog({session, displayLanguage = "", onDisplayLanguageChange, onClose, returnFocusToGrid, onError}: {
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting;
  onDisplayLanguageChange: (language: DisplayLanguageSetting) => void;
  onClose: () => void; returnFocusToGrid: () => void; onError: (error: unknown) => void;
}) {
  const [initialSettings] = useState(() => session.snapshot().workbook.settings);
  const submission = useSessionSubmit({onError}), closed = useRef(false);
  return <SettingsModalView initialSettings={initialSettings} initialDisplayLanguage={displayLanguage}
    returnFocusToGrid={returnFocusToGrid} onClose={() => {closed.current = true; onClose();}} pending={submission.busy} error={submission.error}
    onSave={(settings, language) => {
      if (submission.isBusy()) return false;
      if (settings === initialSettings) {onDisplayLanguageChange(language); return true;}
      return submission.run(() => session.execute({kind: "workbook.setSettings", settings})).then(result => {
        // Ignored (already saving), failed (the error is shown), or the dialog closed or unmounted meanwhile.
        if (!result || closed.current) return false;
        if (result.status === "rejected") {submission.setError(result.message); return false;}
        onDisplayLanguageChange(language);
        return true;
      });
    }} />;
}
