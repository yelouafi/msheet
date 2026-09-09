import {useEffect, useRef, useState} from "react";
import type {WorkbookSession} from "./spreadsheet-ui-session";
import type {DisplayLanguageSetting} from "./display-language";
import {SettingsModalView} from "./SettingsModalView";

export function WorkbookSettingsDialog({session, displayLanguage = "", onDisplayLanguageChange, onClose, returnFocusToGrid, onError}: {
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting;
  onDisplayLanguageChange: (language: DisplayLanguageSetting) => void;
  onClose: () => void; returnFocusToGrid: () => void; onError: (error: unknown) => void;
}) {
  const [initialSettings] = useState(() => session.snapshot().workbook.settings);
  const [pending, setPending] = useState(false), [error, setError] = useState<string>();
  const busy = useRef(false), active = useRef(true);
  useEffect(() => {active.current = true; return () => {active.current = false;};}, []);
  return <SettingsModalView initialSettings={initialSettings} initialDisplayLanguage={displayLanguage}
    returnFocusToGrid={returnFocusToGrid} onCancel={onClose} pending={pending} error={error}
    onSave={(settings, language) => {
      if (busy.current) return;
      busy.current = true; setPending(true); setError(undefined);
      void session.execute({kind: "workbook.setSettings", settings}).then(result => {
        if (!active.current) return;
        if (result.status === "rejected") {setError(result.message); return;}
        onDisplayLanguageChange(language); onClose(); returnFocusToGrid();
      }).catch(failure => {if (active.current) {setError(String(failure)); onError(failure);}})
        .finally(() => {busy.current = false; if (active.current) setPending(false);});
    }} />;
}
