import {
  prepareTextPaste,
  type PreparedTextPaste,
  type TextPastePreparationInput,
} from "@msheet/session";

export interface TextPasteWorkerRequest {
  id: number;
  input: TextPastePreparationInput;
}

export interface TextPasteWorkerResponse {
  id: number;
  prepared: PreparedTextPaste;
}

const workerScope = self as unknown as {
  onmessage: ((event: MessageEvent<TextPasteWorkerRequest>) => void) | null;
  postMessage(message: TextPasteWorkerResponse, transfer: Transferable[]): void;
};

workerScope.onmessage = (event) => {
  const prepared = prepareTextPaste(event.data.input);
  workerScope.postMessage({
    id: event.data.id,
    prepared,
  }, [
    prepared.fractionDigits.buffer as ArrayBuffer,
    prepared.inputIndexes.buffer as ArrayBuffer,
    prepared.kinds.buffer as ArrayBuffer,
    prepared.numericValues.buffer as ArrayBuffer,
    prepared.rowLengths.buffer as ArrayBuffer,
    prepared.sourceFlags.buffer as ArrayBuffer,
    prepared.temporalKinds.buffer as ArrayBuffer,
  ]);
};

export {};
