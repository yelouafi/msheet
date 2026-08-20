import { useEffect } from "react";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import { publishUiFeedback } from "../ui-feedback";

export function isSafeHyperlinkUrl(value: string): boolean {
  if (/\p{Cc}|\s/u.test(value)) return false;
  try {
    const parsed = new URL(value);
    const protocol = parsed.protocol.toLowerCase();
    if (protocol === "http:" || protocol === "https:") {
      return Boolean(parsed.hostname);
    }
    return protocol === "mailto:" && /^[^@\s]+@[^@\s]+$/.test(parsed.pathname);
  } catch {
    return false;
  }
}

export function openSafeHyperlinkUrl(
  value: string,
  openWindow: typeof window.open = window.open.bind(window),
): boolean {
  if (!isSafeHyperlinkUrl(value)) return false;
  const opened = openWindow(value, "_blank", "noopener,noreferrer");
  if (opened) opened.opener = null;
  return true;
}

export function drainHyperlinkHostEvents(): void {
  const { session } = getSpreadsheetSessionRuntimeBinding();
  let event = session.hyperlinks.takeHostEvent();
  while (event) {
    if (event.kind === "blocked" || !openSafeHyperlinkUrl(event.url)) {
      publishUiFeedback({ code: "hyperlinkBlocked" });
    }
    event = session.hyperlinks.takeHostEvent();
  }
}

export function useHyperlinkHostEffects(): void {
  useEffect(() => {
    drainHyperlinkHostEvents();
    return subscribeSpreadsheetSessionRuntimeInvalidation(drainHyperlinkHostEvents);
  }, []);
}
