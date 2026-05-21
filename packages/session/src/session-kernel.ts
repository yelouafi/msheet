import type { SpreadsheetEngine } from "@msheet/workbook";

export interface SessionKernel<TState, TStatePatch> {
  readonly engine: SpreadsheetEngine;
  dismissClipboardOverlay(): void;
  getState(): TState;
  setState(partial: TStatePatch): void;
  withDocumentHistory(action: () => void): void;
  withDocumentHistoryResult<T>(
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ): T;
}
