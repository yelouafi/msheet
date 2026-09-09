import {openSafeHyperlinkUrl} from "./hyperlink-browser";
export {isSafeHyperlinkUrl, openSafeHyperlinkUrl} from "./hyperlink-browser";
import { useEffect } from "react";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import { publishUiFeedback } from "../ui-feedback";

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
