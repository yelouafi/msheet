import {CloseIcon} from "./icons";
import {useContext, type ReactNode} from "react";
import {MessageAreaSlotContext} from "./WorkbookMessageArea";
import type {DisplayLanguageSetting} from "./display-language";
import {getUiStrings} from "./ui-messages";

export type MessageBannerTone = "danger" | "warning" | "info";
const TONES: Readonly<Record<MessageBannerTone, {row: string; button: string}>> = {
  danger: {row: "border-danger/30 bg-danger-subtle text-danger", button: "hover:bg-danger/15 focus-visible:ring-danger"},
  warning: {row: "border-warning/30 bg-warning-subtle text-warning", button: "hover:bg-warning/15 focus-visible:ring-warning"},
  info: {row: "border-border bg-surface-muted text-fg-secondary", button: "hover:bg-surface-hover focus-visible:ring-focus"},
};

/** One row of the message area: tone, text, optional actions and an optional dismiss button. */
export function MessageBanner({tone = "warning", role = "alert", testId, title, children, actions, onDismiss, dismissLabel}: {
  tone?: MessageBannerTone; role?: "alert" | "status" | "note"; testId?: string; title?: string; children: ReactNode;
  actions?: ReactNode; onDismiss?: () => void; dismissLabel?: string;
}) {
  const styles = TONES[tone], slot = useContext(MessageAreaSlotContext);
  // Right side: the action, then the dismiss button, then the message area's queue control.
  return <div role={role} aria-live={role === "status" ? "polite" : undefined} data-testid={testId} data-tone={tone}
    className={`flex shrink-0 items-start justify-between gap-3 border-b px-3 py-1 text-body ${styles.row}`}>
    <div className="min-w-0 break-words" title={title} data-testid="workbook-message-text">{children}</div>
    {actions || onDismiss || slot?.queueControl ? <div className="flex shrink-0 items-center gap-2">
      {actions}
      {onDismiss ? <button type="button" aria-label={dismissLabel} title={dismissLabel}
        className={`rounded-control px-2 py-0.5 focus-visible:ring-2 focus-visible:ring-offset-2 ${styles.button}`}
        onClick={() => {onDismiss(); slot?.afterDismiss();}}><CloseIcon /></button> : null}
      {slot?.queueControl}
    </div> : null}
  </div>;
}

/** Compact app feedback naming a file or workbook; the full name remains available in a tooltip. */
export function WorkbookMessageBanner({name, message, actions, onDismiss, displayLanguage, testId, tone, role}: {
  name?: string; message: (name: string) => string; actions?: ReactNode;
  onDismiss(): void; displayLanguage?: DisplayLanguageSetting; testId?: string; tone?: MessageBannerTone; role?: "alert" | "status";
}) {
  const {t} = getUiStrings(displayLanguage);
  const shortName = name && name.length > 40 ? `${name.slice(0, 40)}…` : name ?? "";
  return <MessageBanner tone={tone} role={role} testId={testId} title={name} actions={actions} onDismiss={onDismiss} dismissLabel={t("recovery.dismiss")}>
    {message(shortName)}
  </MessageBanner>;
}
