import {
  prepareTextPaste,
  type PreparedTextPaste,
  type TextPastePreparationExecutor,
  type TextPastePreparationInput,
} from "@msheet/session";
import type {
  TextPasteWorkerRequest,
  TextPasteWorkerResponse,
} from "./text-paste.worker";

interface PendingTextPastePreparation {
  input: TextPastePreparationInput;
  reject(error: unknown): void;
  resolve(prepared: PreparedTextPaste): void;
}

type TextPasteWorkerFactory = () => Worker;

const MIN_WORKER_TEXT_LENGTH = 100_000;
let nextTextPasteRequestId = 1;

function createWorker(): Worker {
  return new Worker(
    new URL("./text-paste.worker.ts", import.meta.url),
    {
      name: "msheet-text-paste",
      type: "module",
    },
  );
}

export class TextPasteWorkerExecutor implements TextPastePreparationExecutor {
  private readonly pending = new Map<number, PendingTextPastePreparation>();
  private workerUnavailable = false;
  private worker: Worker | null = null;

  constructor(
    private readonly workerFactory: TextPasteWorkerFactory = createWorker,
    private readonly workerTextLength = MIN_WORKER_TEXT_LENGTH,
  ) {}

  prewarm(): void {
    if (this.workerUnavailable) return;
    this.getWorker();
  }

  prepare(input: TextPastePreparationInput): Promise<PreparedTextPaste> {
    if (input.text.length < this.workerTextLength) {
      return Promise.resolve(prepareTextPaste(input));
    }
    if (this.workerUnavailable) {
      return Promise.resolve(prepareTextPaste(input));
    }

    let worker: Worker;
    try {
      worker = this.getWorker();
    } catch {
      this.workerUnavailable = true;
      return Promise.resolve(prepareTextPaste(input));
    }
    const id = nextTextPasteRequestId;
    nextTextPasteRequestId += 1;
    return new Promise<PreparedTextPaste>((resolve, reject) => {
      this.pending.set(id, { input, reject, resolve });
      try {
        worker.postMessage({ id, input } satisfies TextPasteWorkerRequest);
      } catch {
        this.handleWorkerFailure(worker);
      }
    });
  }

  dispose(): void {
    const worker = this.worker;
    this.worker = null;
    if (worker) {
      worker.onmessage = null;
      worker.onerror = null;
      worker.terminate();
    }
    const error = new Error("Text paste worker was disposed.");
    for (const pending of this.pending.values()) pending.reject(error);
    this.pending.clear();
  }

  private getWorker(): Worker {
    if (this.worker) return this.worker;
    const worker = this.workerFactory();
    worker.onmessage = (event: MessageEvent<TextPasteWorkerResponse>) => {
      const pending = this.pending.get(event.data.id);
      if (!pending) return;
      this.pending.delete(event.data.id);
      pending.resolve(event.data.prepared);
    };
    worker.onerror = () => {
      this.handleWorkerFailure(worker);
    };
    this.worker = worker;
    return worker;
  }

  private handleWorkerFailure(worker: Worker): void {
    this.workerUnavailable = true;
    if (this.worker === worker) {
      this.worker = null;
    }
    worker.onmessage = null;
    worker.onerror = null;
    worker.terminate();
    const pendingPreparations = [...this.pending.values()];
    this.pending.clear();
    for (const pending of pendingPreparations) {
      try {
        pending.resolve(prepareTextPaste(pending.input));
      } catch (error) {
        pending.reject(error);
      }
    }
  }
}

export const textPasteWorkerExecutor = new TextPasteWorkerExecutor();
