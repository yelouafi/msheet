import {CloseIcon} from "./icons";
import type {ReactNode} from "react";
import type {DisplayLanguageSetting} from "./display-language";
import {getUiStrings} from "./ui-messages";

/** Compact app feedback; the full name remains available in a tooltip. */
export function WorkbookMessageBanner({name, message, actions, onDismiss, displayLanguage, testId}: {
  name?: string; message: (name: string) => string; actions?: ReactNode;
  onDismiss(): void; displayLanguage?: DisplayLanguageSetting; testId?: string;
}) {
  const {t} = getUiStrings(displayLanguage);
  const shortName = name && name.length > 40 ? `${name.slice(0, 40)}…` : name ?? "";
  return <div role="alert" data-testid={testId} className="flex shrink-0 items-start justify-between gap-3 border-b border-warning/30 bg-warning-subtle px-3 py-1 text-sm text-warning">
    <span className="min-w-0 break-words" title={name} data-testid="workbook-message-text">{message(shortName)}</span>
    <div className="flex shrink-0 items-center gap-2">
      {actions}
      <button type="button" aria-label={t("recovery.dismiss")} title={t("recovery.dismiss")} className="rounded px-2 py-0.5 hover:bg-warning/15 focus-visible:ring-2 focus-visible:ring-warning focus-visible:ring-offset-2" onClick={onDismiss}><CloseIcon /></button>
    </div>
  </div>;
}
