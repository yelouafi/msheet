import {CloseIcon} from "./icons";
import {useEffect, useRef, useState, useSyncExternalStore} from "react";
import type {WorkbookSession} from "./spreadsheet-ui-session";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

type Feedback = NonNullable<ReturnType<WorkbookSession["snapshot"]>["sheetCommandFeedback"]>;
const labels = {
  added: "feedback.sheetAdded", copied: "feedback.sheetCopied", deleted: "feedback.sheetDeleted",
  hidden: "feedback.sheetHidden", moved: "feedback.sheetMoved", renamed: "feedback.sheetRenamed",
  "color-set": "feedback.sheetTabColorSet", "color-cleared": "feedback.sheetTabColorCleared", unhidden: "feedback.sheetUnhidden",
} as const satisfies Record<Feedback["kind"], UiMessageKey>;

/** Session-scoped announcements; mounting does not replay earlier commands. */
export function WorkbookSheetFeedback({session, displayLanguage}: {session: WorkbookSession; displayLanguage?: DisplayLanguageSetting}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), {t} = getUiStrings(displayLanguage);
  const seen = useRef(snapshot.sheetCommandFeedback?.id ?? 0), timers = useRef(new Map<number, ReturnType<typeof setTimeout>>());
  const [messages, setMessages] = useState<readonly Feedback[]>([]);
  const feedback = snapshot.sheetCommandFeedback;
  useEffect(() => {
    seen.current = feedback?.id ?? 0;
    setMessages(current => current.length ? [] : current);
    return () => {timers.current.forEach(clearTimeout); timers.current.clear();};
  }, [session]);
  useEffect(() => {
    if (!feedback || feedback.id <= seen.current) return;
    seen.current = feedback.id;
    setMessages(current => [...current.filter(item => item.kind !== feedback.kind || feedback.kind !== "added" && item.name !== feedback.name), feedback].slice(-3));
    timers.current.set(feedback.id, setTimeout(() => {
      setMessages(current => current.filter(item => item.id !== feedback.id)); timers.current.delete(feedback.id);
    }, 2800));
  }, [feedback]);
  useEffect(() => {
    const visible = new Set(messages.map(message => message.id));
    for (const [id, timer] of timers.current) if (!visible.has(id)) {clearTimeout(timer); timers.current.delete(id);}
  }, [messages]);
  return <div data-testid="workbook-sheet-feedback" aria-live="polite" aria-atomic="false"
    className="pointer-events-none fixed bottom-16 right-4 z-(--layer-floating) flex w-[min(360px,calc(100vw-32px))] flex-col items-end gap-2">
    {messages.map(item => <div key={item.id} role="status" className="pointer-events-auto flex max-w-full items-start gap-2 rounded-lg border border-border bg-fg px-3 py-2 text-xs text-surface shadow-popover">
      <span>{t(labels[item.kind], {detail: item.name})}</span>
      <button type="button" aria-label={t("feedback.dismiss")} title={t("feedback.dismiss")} className="shrink-0 px-1" onClick={() => setMessages(current => current.filter(message => message.id !== item.id))}><CloseIcon /></button>
    </div>)}
  </div>;
}
