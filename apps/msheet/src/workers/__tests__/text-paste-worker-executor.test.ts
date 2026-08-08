import { describe, expect, it } from "vitest";
import {
  prepareTextPaste,
  type TextPastePreparationInput,
} from "@msheet/session";
import { getPreparedCellInput } from "@msheet/workbook";
import {
  TextPasteWorkerExecutor,
} from "../text-paste-worker-executor";
import type {
  TextPasteWorkerRequest,
  TextPasteWorkerResponse,
} from "../text-paste.worker";

const INPUT: TextPastePreparationInput = {
  settings: {
    dateOrderPreference: "mdy",
    decimalSeparator: ".",
    functionLanguage: "en",
    locale: "en-US",
    thousandsSeparator: ",",
  },
  text: "North\t25%",
};

class FakeWorker {
  onerror: ((event: ErrorEvent) => void) | null = null;
  onmessage: ((event: MessageEvent<TextPasteWorkerResponse>) => void) | null = null;
  postedMessage: TextPasteWorkerRequest | null = null;
  terminated = false;

  postMessage(message: TextPasteWorkerRequest): void {
    this.postedMessage = message;
  }

  terminate(): void {
    this.terminated = true;
  }

  complete(): void {
    if (!this.postedMessage) throw new Error("Expected a worker request.");
    this.onmessage?.({
      data: {
        id: this.postedMessage.id,
        prepared: prepareTextPaste(this.postedMessage.input),
      },
    } as MessageEvent<TextPasteWorkerResponse>);
  }
}

class PostMessageFailingWorker extends FakeWorker {
  override postMessage(): void {
    throw new Error("postMessage blocked by browser policy");
  }
}

describe("TextPasteWorkerExecutor", () => {
  it("keeps small clipboard payloads on the synchronous path", async () => {
    let workerCreated = false;
    const executor = new TextPasteWorkerExecutor(() => {
      workerCreated = true;
      return new FakeWorker() as unknown as Worker;
    }, 1_000);

    const prepared = await executor.prepare(INPUT);

    expect(workerCreated).toBe(false);
    expect(Array.from({ length: prepared.kinds.length }, (_, index) => (
      getPreparedCellInput(prepared, index)
    ))).toEqual(["North", "25%"]);
  });

  it("resolves large preparation through a reusable worker", async () => {
    const worker = new FakeWorker();
    const executor = new TextPasteWorkerExecutor(
      () => worker as unknown as Worker,
      1,
    );

    const pending = executor.prepare(INPUT);
    expect(worker.postedMessage?.input).toEqual(INPUT);
    worker.complete();

    const prepared = await pending;
    expect(Array.from({ length: prepared.kinds.length }, (_, index) => (
      getPreparedCellInput(prepared, index)
    ))).toEqual(["North", "25%"]);
    expect(worker.terminated).toBe(false);
  });

  it("falls back synchronously when posting to the worker fails", async () => {
    const worker = new PostMessageFailingWorker();
    const executor = new TextPasteWorkerExecutor(
      () => worker as unknown as Worker,
      1,
    );

    const prepared = await executor.prepare(INPUT);

    expect(Array.from({ length: prepared.kinds.length }, (_, index) => (
      getPreparedCellInput(prepared, index)
    ))).toEqual(["North", "25%"]);
    expect(worker.terminated).toBe(true);
  });

  it("falls back synchronously after an asynchronous worker load error", async () => {
    const worker = new FakeWorker();
    let workerCreations = 0;
    const executor = new TextPasteWorkerExecutor(
      () => {
        workerCreations += 1;
        return worker as unknown as Worker;
      },
      1,
    );
    executor.prewarm();
    const pending = executor.prepare(INPUT);

    worker.onerror?.({ message: "module load blocked" } as ErrorEvent);
    const prepared = await pending;
    const subsequentPrepared = await executor.prepare(INPUT);

    expect(Array.from({ length: prepared.kinds.length }, (_, index) => (
      getPreparedCellInput(prepared, index)
    ))).toEqual(["North", "25%"]);
    expect(Array.from({ length: subsequentPrepared.kinds.length }, (_, index) => (
      getPreparedCellInput(subsequentPrepared, index)
    ))).toEqual(["North", "25%"]);
    expect(workerCreations).toBe(1);
    expect(worker.terminated).toBe(true);
  });

  it("rejects pending work when disposed", async () => {
    const worker = new FakeWorker();
    const executor = new TextPasteWorkerExecutor(
      () => worker as unknown as Worker,
      1,
    );
    const pending = executor.prepare(INPUT);

    executor.dispose();

    await expect(pending).rejects.toThrow("disposed");
    expect(worker.terminated).toBe(true);
  });
});
