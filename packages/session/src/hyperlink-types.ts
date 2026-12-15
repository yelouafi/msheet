export type HyperlinkTargetKind =
  | "url"
  | "email"
  | "sheet"
  | "range"
  | "namedRange";

export interface HyperlinkAuthoringDraft {
  displayText: string;
  sheetId: string;
  targetKind: HyperlinkTargetKind;
  targetText: string;
  tooltip: string;
}

export type HyperlinkErrorCode =
  | "alreadyExists"
  | "editing"
  | "invalidEmail"
  | "invalidReference"
  | "wholeAxisUnsupported"
  | "invalidUrl"
  | "missingTarget"
  | "noHyperlink"
  | "notActiveCell"
  | "unknownName"
  | "unknownSheet"
  | "unsafeProtocol"
  | "writeRejected";

